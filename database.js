/* AYUSHMAN PORTAL DATABASE */

(function () {
  let records = [];

  function clean(value) {
    return String(value || "")
      .trim()
      .toLowerCase()
      .replace(/\s+/g, " ");
  }

  function getColumn(row, names) {
    const keys = Object.keys(row);

    for (const name of names) {
      const key = keys.find(
        k => clean(k) === clean(name)
      );

      if (key !== undefined) {
        return row[key];
      }
    }

    return "";
  }

  function prepare(row) {
    return {
      state: getColumn(row, ["State", "राज्य"]),
      district: getColumn(row, ["District", "जिला"]),
      block: getColumn(row, ["Block", "ब्लॉक", "तहसील"]),
      village: getColumn(row, ["Village", "गांव", "गाँव"]),
      name: getColumn(row, ["Name", "नाम"]),
      family: getColumn(row, ["Family Head", "मुखिया", "परिवार के मुखिया का नाम"])
    };
  }

  async function loadFile(file) {
    if (!window.XLSX) {
      throw new Error("Excel library उपलब्ध नहीं है");
    }

    const buffer = await file.arrayBuffer();

    const workbook = XLSX.read(buffer, {
      type: "array"
    });

    const sheet = workbook.Sheets[
      workbook.SheetNames[0]
    ];

    const rows = XLSX.utils.sheet_to_json(sheet, {
      defval: ""
    });

    records = rows.map(prepare);

    return records.length;
  }

  function search(criteria) {
    const fields = [
      "state",
      "district",
      "block",
      "village",
      "name",
      "family"
    ];

    return records.filter(record => {
      return fields.every(field => {
        const query = clean(criteria[field]);

        if (!query) return true;

        return clean(record[field]).includes(query);
      });
    });
  }

  window.AyushmanDB = {
    loadFile: loadFile,
    search: search,
    count: function () {
      return records.length;
    }
  };

})();
