const axios = require("axios");
const xlsx = require("xlsx");
require("dotenv").config();

const API_ACESS_TOKEN = process.env.API_TOKEN;

const headers = {
  Authorization: `Bearer ${API_ACESS_TOKEN}`,
  "Content-Type": "application/json",
};

const BASE_URL = "https://api.hubapi.com";

function readExcel() {
  const workbook = xlsx.readFile("contacts.xlsx");
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  return xlsx.utils.sheet_to_json(sheet);
}

async function getContactByEmail(email) {
  try {
    const res = await axios.post(
      `https://api.hubapi.com/crm/v3/objects/contacts/search`,
      {
        filterGroups: [
          {
            filters: [
              {
                propertyName: "email",
                operator: "EQ",
                value: email,
              },
            ],
          },
        ],
        properties: ["email"],
        limit: 1,
      },
      { headers }
    );

    if (res.data.total > 0) {
      return res.data.results[0];
    }

    return null;
  } catch (err) {
    console.log("SEARCH ERROR:", err.response?.data || err.message);
    return null;
  }
}

async function createContact(name, email, phone) {
  const res = await axios.post(
    `${BASE_URL}/crm/v3/objects/contacts`,
    {
      properties: {
        firstname: name,
        email: email,
        phone: phone,
      },
    },
    { headers }
  );

  return res.data.id;
}

async function updateContact(id, name, phone) {
  await axios.patch(
    `${BASE_URL}/crm/v3/objects/contacts/${id}`,
    {
      properties: {
        firstname: name,
        phone: phone,
      },
    },
    { headers }
  );
}

async function upsertContact(row) {
  const existing = await getContactByEmail(row.email);

  if (existing) {
    await updateContact(existing.id, row.name, row.phone);
    return existing.id;
  }

  return await createContact(row.name, row.email, row.phone);
}



async function createDeal(name, value) {
  const res = await axios.post(
    `${BASE_URL}/crm/v3/objects/deals`,
    {
      properties: {
        dealname: name,
        amount: value,
        pipeline: "default",
        dealstage: "appointmentscheduled",
      },
    },
    { headers }
  );

  return res.data.id;
}

async function associate(dealId, contactId) {
  await axios.put(
    `https://api.hubapi.com/crm/v3/objects/deals/${dealId}/associations/contacts/${contactId}/deal_to_contact`,
    null,
    { headers }
  );
}

async function run() {
  const rows = readExcel();

  for (const row of rows) {
    try {
      console.log("Processing:", row.email);

      const contactId = await upsertContact(row);
      const dealId = await createDeal(row.deal_name, row.deal_value);
      await associate(dealId, contactId);

      console.log("SUCCESS:", row.email);
    } catch (err) {
      console.log("ERROR:", row.email, err.response?.data || err.message);
    }
  }
}

run();