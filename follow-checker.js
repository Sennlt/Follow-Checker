// Follow Checker: lists accounts you follow that don't follow you back.
//
// How to use: log in at instagram.com, open DevTools (F12) > Console,
// paste this whole file and press Enter.
//
// It only reads your lists. It never follows or unfollows anyone.
// It uses Instagram's unofficial web addresses, so it can stop working,
// results can be incomplete, and running it often can get your account
// temporarily restricted. Use it at your own risk.

(async () => {
  if (location.hostname !== "www.instagram.com") {
    console.error("Open https://www.instagram.com, log in, then run this again.");
    return;
  }
  const userId = document.cookie.match(/ds_user_id=(\d+)/)?.[1];
  if (!userId) {
    console.error("Log in to Instagram first, then run this again.");
    return;
  }
  if (window.followCheckerRunning) {
    console.warn("Follow Checker is already running. Please wait.");
    return;
  }
  window.followCheckerRunning = true;

  const pause = () => new Promise((done) => setTimeout(done, 1000 + Math.random() * 1500));

  const request = async (path) => {
    const response = await fetch(path, {
      credentials: "include",
      headers: { "X-IG-App-ID": "936619743392459" },
    });
    if (response.status === 429) {
      throw new Error("Too many requests. Wait a few hours before trying again.");
    }
    const data = await response.json().catch(() => null);
    if (!response.ok || !data) {
      throw new Error(`Instagram didn't send the data (status ${response.status}). Don't retry right away.`);
    }
    return data;
  };

  // Loads "followers" or "following". If names are missing, it tries once more.
  const getList = async (list, expected) => {
    const found = new Map();
    for (let pass = 1; pass <= 2; pass++) {
      const seen = new Set();
      let cursor = "";
      do {
        seen.add(cursor);
        let path = `/api/v1/friendships/${userId}/${list}/?count=50`;
        if (cursor) path += `&max_id=${encodeURIComponent(cursor)}`;
        const data = await request(path);
        data.users.forEach((user) => found.set(String(user.pk), user.username));
        cursor = data.next_max_id ? String(data.next_max_id) : "";
        console.log(`Loading ${list}: ${found.size}${expected ? " of " + expected : ""}`);
        await pause();
      } while (cursor && !seen.has(cursor));

      if (!expected || found.size >= expected) break;
      if (pass === 1) console.log(`Some ${list} are missing. Checking once more...`);
    }
    return found;
  };

  // Builds a real .xlsx file (a ZIP of XML files), so no extra library is needed
  const saveExcel = (names) => {
    const text = (ref, value, style) =>
      `<c r="${ref}" s="${style}" t="inlineStr"><is><t>${value}</t></is></c>`;
    const rows = names.map((name, i) => {
      const r = i + 2;
      const url = `https://www.instagram.com/${name}/`;
      return `<row r="${r}" ht="20" customHeight="1">` +
        `<c r="A${r}" s="2"><v>${i + 1}</v></c>` +
        text(`B${r}`, name, 3) +
        `<c r="C${r}" s="4" t="str"><f>HYPERLINK("${url}","${url}")</f><v>${url}</v></c></row>`;
    }).join("");

    const longest = Math.max(...names.map((name) => name.length));
    const column = (n, width) => `<col min="${n}" max="${n}" width="${width}" customWidth="1"/>`;
    const main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
    const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const type = "application/vnd.openxmlformats-officedocument.spreadsheetml";
    const relations = (list) =>
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      list.map(([kind, target], i) => `<Relationship Id="rId${i + 1}" Type="${rel}/${kind}" Target="${target}"/>`).join("") +
      "</Relationships>";
    const font = (extra, color) => `<font>${extra}<sz val="11"/><color rgb="${color}"/><name val="Calibri"/></font>`;
    const style = (fontId, fillId, align) =>
      `<xf fontId="${fontId}" fillId="${fillId}" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">` +
      `<alignment horizontal="${align}" vertical="center"/></xf>`;

    const files = {
      "[Content_Types].xml":
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        `<Override PartName="/xl/workbook.xml" ContentType="${type}.sheet.main+xml"/>` +
        `<Override PartName="/xl/styles.xml" ContentType="${type}.styles+xml"/>` +
        `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${type}.worksheet+xml"/></Types>`,
      "_rels/.rels": relations([["officeDocument", "xl/workbook.xml"]]),
      "xl/workbook.xml":
        `<workbook ${main} xmlns:r="${rel}"><sheets><sheet name="Not following back" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      "xl/_rels/workbook.xml.rels": relations([["worksheet", "worksheets/sheet1.xml"], ["styles", "styles.xml"]]),
      "xl/styles.xml":
        `<styleSheet ${main}><fonts count="3">` +
        font("", "FF1F2328") + font("<b/>", "FFFFFFFF") + font("<u/>", "FF1155CC") +
        '</fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1F3A5F"/></patternFill></fill></fills>' +
        '<borders count="2"><border/><border><bottom style="thin"><color rgb="FFD9DDE3"/></bottom></border></borders>' +
        '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf/>' +
        style(1, 2, "left") + style(0, 0, "center") + style(0, 0, "left") + style(2, 0, "left") +
        '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
      "xl/worksheets/sheet1.xml":
        `<worksheet ${main}><sheetViews><sheetView workbookViewId="0">` +
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
        "<cols>" + column(1, 7) + column(2, Math.max(longest + 4, 20)) + column(3, longest + 34) + "</cols>" +
        '<sheetData><row r="1" ht="24" customHeight="1">' +
        text("A1", "No.", 1) + text("B1", "Username", 1) + text("C1", "Profile link", 1) +
        `</row>${rows}</sheetData><autoFilter ref="A1:C${names.length + 1}"/></worksheet>`,
    };

    // Pack the XML files into a ZIP (no compression)
    const crc32 = (bytes) => {
      let crc = -1;
      for (const byte of bytes) {
        crc ^= byte;
        for (let k = 0; k < 8; k++) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1));
      }
      return (crc ^ -1) >>> 0;
    };
    const header = (size, fields) => {
      const view = new DataView(new ArrayBuffer(size));
      for (const [offset, bytes, value] of fields) {
        view[bytes === 2 ? "setUint16" : "setUint32"](offset, value, true);
      }
      return new Uint8Array(view.buffer);
    };

    const encoder = new TextEncoder();
    const parts = [], directory = [];
    let offset = 0;
    for (const [path, content] of Object.entries(files)) {
      const name = encoder.encode(path);
      const data = encoder.encode(content);
      const crc = crc32(data);
      const local = header(30, [[0, 4, 0x04034b50], [4, 2, 20], [12, 2, 33], [14, 4, crc],
        [18, 4, data.length], [22, 4, data.length], [26, 2, name.length]]);
      const entry = header(46, [[0, 4, 0x02014b50], [4, 2, 20], [6, 2, 20], [14, 2, 33], [16, 4, crc],
        [20, 4, data.length], [24, 4, data.length], [28, 2, name.length], [42, 4, offset]]);
      parts.push(local, name, data);
      directory.push(entry, name);
      offset += local.length + name.length + data.length;
    }
    const size = directory.reduce((sum, part) => sum + part.length, 0);
    const count = Object.keys(files).length;
    const end = header(22, [[0, 4, 0x06054b50], [8, 2, count], [10, 2, count], [12, 4, size], [16, 4, offset]]);

    const link = document.createElement("a");
    link.href = URL.createObjectURL(new Blob([...parts, ...directory, end], { type: `${type}.sheet` }));
    link.download = "not-following-back.xlsx";
    document.body.append(link);
    link.click();
    link.remove();
  };

  try {
    // Your profile totals, used to check that the lists are complete
    const profile = await request(`/api/v1/users/${userId}/info/`)
      .then((data) => data.user)
      .catch(() => null);

    const followers = await getList("followers", profile?.follower_count);
    const following = await getList("following", profile?.following_count);

    const result = [...following]
      .filter(([id]) => !followers.has(id))
      .map(([, username]) => username)
      .sort();
    window.notFollowingBack = result;

    console.log(`%cNot following you back: ${result.length}`, "font-size:18px;font-weight:bold");
    console.table(result.map((username) => ({
      username,
      profile: `https://www.instagram.com/${username}/`,
    })));
    console.log('To copy the names, type: copy(notFollowingBack.join("\\n"))');

    if (result.length) {
      window.downloadExcel = () => {
        saveExcel(result);
        return "Excel file downloaded. Check your Downloads folder.";
      };
      console.log(
        "%cDownload as an Excel file? Type downloadExcel() and press Enter. If not, just ignore this.",
        "font-size:14px;font-weight:bold"
      );
    }

    const short = (map, total) => total && map.size < total;
    if (!profile) {
      console.warn("Couldn't check whether the lists are complete. Check names before unfollowing.");
    } else if (short(followers, profile.follower_count) || short(following, profile.following_count)) {
      console.warn(
        `The lists may be incomplete (followers ${followers.size}/${profile.follower_count}, ` +
        `following ${following.size}/${profile.following_count}). Check names before unfollowing.`
      );
    }
  } catch (error) {
    console.error("Follow Checker stopped. " + error.message);
  } finally {
    window.followCheckerRunning = false;
  }
})();