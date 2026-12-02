import { describe, it } from "node:test";
import assert from "node:assert/strict";
import {
  AmsHttpError,
  buildAmsObjectUrl,
  defaultImageFilename,
  extensionFromContentType,
  extractChatImages,
  fetchAmsBinary,
  isAllowedAmsHost,
  isAmsObjectId,
  isConversationId,
  normalizeAmsUrl,
  resolveOutputPath,
  sanitizeFilenamePart,
  validateDownloadArgs,
} from "../src/chat-media.js";

describe("isAllowedAmsHost", () => {
  it("accepts Microsoft Teams and Skype AMS hosts", () => {
    assert.equal(isAllowedAmsHost("jp-prod.asyncgw.teams.microsoft.com"), true);
    assert.equal(isAllowedAmsHost("us-prod.asyncgw.teams.microsoft.com"), true);
    assert.equal(isAllowedAmsHost("api.asm.skype.com"), true);
    assert.equal(isAllowedAmsHost("eu-api.asm.skype.com"), true);
    assert.equal(isAllowedAmsHost("jp.ng.msg.teams.microsoft.com"), true);
    assert.equal(isAllowedAmsHost("teams.microsoft.com"), true);
    assert.equal(isAllowedAmsHost("API.ASM.SKYPE.COM."), true);
  });

  it("rejects untrusted or lookalike hosts", () => {
    assert.equal(isAllowedAmsHost("example.com"), false);
    assert.equal(isAllowedAmsHost("asyncgw.teams.microsoft.com.evil.com"), false);
    assert.equal(isAllowedAmsHost("notasm.skype.com"), false);
    assert.equal(isAllowedAmsHost("statics.teams.cdn.office.net"), false);
    assert.equal(isAllowedAmsHost(""), false);
  });
});

describe("normalizeAmsUrl & buildAmsObjectUrl", () => {
  const sampleId = "0-wjp-d1-02e9a669aa2f7373152b39979b416057";
  const sampleUrl = `https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${sampleId}/views/imgo`;

  it("preserves valid AMS URL and extracts objectId", () => {
    const res = normalizeAmsUrl(sampleUrl);
    assert.equal(res.url, sampleUrl);
    assert.equal(res.objectId, sampleId);
  });

  it("appends default or custom view when URL points to object root", () => {
    const rootUrl = `https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${sampleId}`;
    assert.equal(
      normalizeAmsUrl(rootUrl).url,
      `https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${sampleId}/views/imgo`
    );
    assert.equal(
      normalizeAmsUrl(`${rootUrl}/`, "imgpsh_fullsize_anim").url,
      `https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${sampleId}/views/imgpsh_fullsize_anim`
    );
  });

  it("overrides view segment when viewOverride is provided", () => {
    const res = normalizeAmsUrl(sampleUrl, "img_small");
    assert.equal(
      res.url,
      `https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${sampleId}/views/img_small`
    );
  });

  it("rejects non-HTTPS, untrusted hosts, and invalid views", () => {
    assert.throws(() => normalizeAmsUrl(sampleUrl.replace("https://", "http://")), /https/i);
    assert.throws(() => normalizeAmsUrl("https://evil.example.com/v1/objects/abc/views/imgo"), /Unsupported host/);
    assert.throws(() => normalizeAmsUrl(sampleUrl, "../bad"), /Invalid AMS view/);
    assert.throws(() => normalizeAmsUrl("not-a-url"), /Invalid URL/);
  });

  it("builds global AMS URL from objectId", () => {
    assert.equal(
      buildAmsObjectUrl(sampleId),
      `https://api.asm.skype.com/v1/objects/${sampleId}/views/imgo`
    );
    assert.equal(
      buildAmsObjectUrl(sampleId, "imgpsh_fullsize_anim"),
      `https://api.asm.skype.com/v1/objects/${sampleId}/views/imgpsh_fullsize_anim`
    );
    assert.throws(() => buildAmsObjectUrl("../secret"), /Invalid AMS object ID/);
  });
});

describe("extractChatImages", () => {
  const id1 = "0-wjp-d1-02e9a669aa2f7373152b39979b416057";
  const id2 = "0-ejp-d1-dfa546bc814d146efa803f0f861e7f46";

  it("extracts AMS images and ignores Teams emoticons", () => {
    const html = [
      `<p>確認お願いします</p>`,
      `<img itemscope="" itemtype="http://schema.skype.com/Emoji" itemid="thanks" src="https://statics.teams.cdn.office.net/evergreen-assets/personal-expressions/v2/assets/emoticons/thanks/default/20_f.png" alt="🙇‍♀️">`,
      `<img src="https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${id1}/views/imgo" itemtype="http://schema.skype.com/AMSImage" itemscope="png" width="740" height="42" alt="画像" itemid="${id1}">`,
    ].join("");

    const images = extractChatImages({ content: html, amsreferences: [id1] });
    assert.equal(images.length, 1);
    assert.deepEqual(images[0], {
      objectId: id1,
      url: `https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${id1}/views/imgo`,
      width: 740,
      height: 42,
      alt: "画像",
      format: "png",
    });
  });

  it("merges amsreferences that are not present in HTML and applies view override", () => {
    const html = `<img src="https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${id1}/views/imgo" itemtype="http://schema.skype.com/AMSImage" itemid="${id1}">`;
    const images = extractChatImages(
      { content: html, amsreferences: [id1, id2] },
      { view: "imgpsh_fullsize_anim" }
    );
    assert.equal(images.length, 2);
    assert.equal(
      images[0].url,
      `https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${id1}/views/imgpsh_fullsize_anim`
    );
    assert.equal(
      images[1].url,
      `https://api.asm.skype.com/v1/objects/${id2}/views/imgpsh_fullsize_anim`
    );
  });

  it("decodes HTML entities in img src attributes", () => {
    const html = `<img src="https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${id1}/views/imgo?a=1&amp;b=2" itemtype="http://schema.skype.com/AMSImage">`;
    const images = extractChatImages({ content: html });
    assert.equal(images.length, 1);
    assert.equal(
      images[0].url,
      `https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${id1}/views/imgo?a=1&b=2`
    );
  });
});

describe("extensionFromContentType & filename helpers", () => {
  it("maps standard MIME types", () => {
    assert.equal(extensionFromContentType("image/jpeg"), ".jpg");
    assert.equal(extensionFromContentType("image/png; charset=binary"), ".png");
    assert.equal(extensionFromContentType("image/webp"), ".webp");
    assert.equal(extensionFromContentType("image/gif"), ".gif");
  });

  it("falls back to magic bytes when MIME is generic", () => {
    assert.equal(
      extensionFromContentType("application/octet-stream", new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d])),
      ".png"
    );
    assert.equal(
      extensionFromContentType(undefined, new Uint8Array([0xff, 0xd8, 0xff, 0xe0])),
      ".jpg"
    );
    assert.equal(
      extensionFromContentType(undefined, new Uint8Array([0x52, 0x49, 0x46, 0x46, 0, 0, 0, 0, 0x57, 0x45, 0x42, 0x50])),
      ".webp"
    );
  });

  it("falls back to format hint then .bin", () => {
    assert.equal(extensionFromContentType(undefined, undefined, "png"), ".png");
    assert.equal(extensionFromContentType(undefined, undefined, "jpeg"), ".jpg");
    assert.equal(extensionFromContentType(undefined, undefined, "../evil"), ".bin");
  });

  it("sanitizes filenames safely", () => {
    assert.equal(sanitizeFilenamePart("../../etc/passwd"), "etc_passwd");
    assert.equal(sanitizeFilenamePart("..."), "teams-image");
    assert.equal(defaultImageFilename("0-wjp-d1-abc", ".jpg", 0), "0-wjp-d1-abc.jpg");
    assert.equal(defaultImageFilename(undefined, ".png", 2), "teams-image-3.png");
  });
});

describe("resolveOutputPath", () => {
  it("handles file path, trailing slash dir, existing dir, and multiple images", () => {
    const used = new Set<string>();
    assert.equal(
      resolveOutputPath({
        output: "/tmp/custom.jpg",
        multiple: false,
        defaultName: "id.jpg",
        usedPaths: used,
        isExistingDir: () => false,
        isExistingFile: () => false,
      }),
      "/tmp/custom.jpg"
    );

    const used2 = new Set<string>();
    assert.equal(
      resolveOutputPath({
        output: "/tmp/imgs/",
        multiple: false,
        defaultName: "id.jpg",
        usedPaths: used2,
        isExistingDir: () => false,
        isExistingFile: () => false,
      }),
      "/tmp/imgs/id.jpg"
    );

    const used3 = new Set<string>();
    assert.equal(
      resolveOutputPath({
        output: "/tmp/existing",
        multiple: false,
        defaultName: "id.jpg",
        usedPaths: used3,
        isExistingDir: (p) => p === "/tmp/existing",
        isExistingFile: () => false,
      }),
      "/tmp/existing/id.jpg"
    );

    const usedMulti = new Set<string>();
    assert.equal(
      resolveOutputPath({
        output: "/tmp/batch",
        multiple: true,
        defaultName: "dup.jpg",
        usedPaths: usedMulti,
        isExistingDir: () => false,
        isExistingFile: () => false,
      }),
      "/tmp/batch/dup.jpg"
    );
    assert.equal(
      resolveOutputPath({
        output: "/tmp/batch",
        multiple: true,
        defaultName: "dup.jpg",
        usedPaths: usedMulti,
        isExistingDir: () => false,
        isExistingFile: () => false,
      }),
      "/tmp/batch/dup-2.jpg"
    );

    assert.throws(
      () =>
        resolveOutputPath({
          output: "/tmp/file.png",
          multiple: true,
          defaultName: "a.png",
          usedPaths: new Set(),
          isExistingDir: () => false,
          isExistingFile: (p) => p === "/tmp/file.png",
        }),
      /existing file/
    );
  });
});

describe("validateDownloadArgs", () => {
  const convId = "19:1caa5fbd-6a14-4bd0-a3c1-431b60885aa2_9063ce23-e5fa-4f4d-b15a-1158aea83021@unq.gbl.spaces";
  const objId = "0-wjp-d1-02e9a669aa2f7373152b39979b416057";
  const url = `https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/${objId}/views/imgo`;

  it("classifies URL, objectId, message, and conversation --list", () => {
    assert.equal(isConversationId(convId), true);
    assert.equal(isAmsObjectId(objId), true);

    assert.equal(validateDownloadArgs(url, undefined, {}).kind, "url");
    assert.equal(validateDownloadArgs(objId, undefined, {}).kind, "object");
    assert.deepEqual(validateDownloadArgs(convId, "1796025676960", {}), {
      kind: "message",
      conversationId: convId,
      messageId: "1796025676960",
      list: false,
    });
    assert.deepEqual(validateDownloadArgs(convId, undefined, { list: true }), {
      kind: "conversation-list",
      conversationId: convId,
    });
  });

  it("rejects conflicting or incomplete arguments", () => {
    assert.throws(() => validateDownloadArgs(url, undefined, { output: "a", outDir: "b" }), /together/);
    assert.throws(() => validateDownloadArgs(url, "12345", {}), /messageId/);
    assert.throws(() => validateDownloadArgs(url, undefined, { list: true }), /--list/);
    assert.throws(() => validateDownloadArgs(objId, undefined, { list: true }), /--list/);
    assert.throws(() => validateDownloadArgs(convId, undefined, {}), /Message ID is required/);
    assert.throws(() => validateDownloadArgs(convId, "123", { limit: 0 }), /--limit/);
  });
});

describe("fetchAmsBinary", () => {
  const sampleUrl = "https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/0-wjp-d1-02e9a669aa2f7373152b39979b416057/views/imgo";

  it("sends Authorization: skype_token header and returns binary payload", async () => {
    const calls: Array<{ url: string; auth: string | undefined }> = [];
    const mockFetch: typeof fetch = async (input, init) => {
      const hdrs = (init?.headers ?? {}) as Record<string, string>;
      calls.push({ url: String(input), auth: hdrs.Authorization });
      return new Response(new Uint8Array([0xff, 0xd8, 0xff, 0xe0]), {
        status: 200,
        headers: { "content-type": "image/jpeg" },
      });
    };

    const res = await fetchAmsBinary(sampleUrl, "SECRET_TOKEN", mockFetch);
    assert.equal(res.contentType, "image/jpeg");
    assert.equal(res.data.length, 4);
    assert.equal(calls.length, 1);
    assert.equal(calls[0].auth, "skype_token SECRET_TOKEN");
  });

  it("strips Authorization header when redirected to a non-AMS host", async () => {
    const calls: Array<{ url: string; auth: string | undefined }> = [];
    const mockFetch: typeof fetch = async (input, init) => {
      const url = String(input);
      const hdrs = (init?.headers ?? {}) as Record<string, string>;
      calls.push({ url, auth: hdrs.Authorization });
      if (calls.length === 1) {
        return new Response(null, {
          status: 302,
          headers: { location: "https://cdn.example.net/signed-image.png" },
        });
      }
      return new Response(new Uint8Array([0x89, 0x50, 0x4e, 0x47]), {
        status: 200,
        headers: { "content-type": "image/png" },
      });
    };

    const res = await fetchAmsBinary(sampleUrl, "SECRET_TOKEN", mockFetch);
    assert.equal(calls.length, 2);
    assert.equal(calls[0].auth, "skype_token SECRET_TOKEN");
    assert.equal(calls[1].auth, undefined);
    assert.equal(res.contentType, "image/png");
    assert.equal(res.finalUrl, "https://cdn.example.net/signed-image.png");
  });

  it("throws AmsHttpError on 403/401 and refuses HTTP redirect", async () => {
    const errFetch: typeof fetch = async () => new Response("Forbidden", { status: 403 });
    await assert.rejects(
      () => fetchAmsBinary(sampleUrl, "TOKEN", errFetch),
      (err: unknown) => err instanceof AmsHttpError && err.status === 403
    );

    const httpRedirectFetch: typeof fetch = async () =>
      new Response(null, { status: 302, headers: { location: "http://insecure.example.com/a.jpg" } });
    await assert.rejects(() => fetchAmsBinary(sampleUrl, "TOKEN", httpRedirectFetch), /non-HTTPS/i);
  });
});
