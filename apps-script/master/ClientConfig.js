
const CLIENT_CONFIG = Object.freeze({

  CLIENT_NAME: 'IndiRepair - NewJaisa TEST',

  MODE: 'LIVE',
  LIVE_APPROVED: true,

  TEST_RECIPIENT: 'disha.indirepair@gmail.com',

  MAIN: 'Sheet1',

  FROM: 'disha.indirepair@gmail.com',

  INTAKE_SENDERS: ['disha.indirepair@gmail.com'],
  APPROVAL_SENDERS: ['disha.indirepair@gmail.com'],
  REPLY_RECIPIENTS: ['disha.indirepair@gmail.com'],

  QUERY: 'from:disha.indirepair@gmail.com -in:trash -in:spam',

  ALIAS: Session.getEffectiveUser().getEmail(),
  REPLY_TO: Session.getEffectiveUser().getEmail(),

  BCC: '',

  SENDER_NAME: 'IndiRepair TEST',
  SIGNATURE: 'IndiRepair TEST Team',

  TECHNICIANS: [
    {
      name: 'Shafique',
      email: 'disha.indirepair@gmail.com',
      aliases: ['shafique', 'shafiquekhan']
    },
    {
      name: 'Shivam',
      email: 'disha.indirepair@gmail.com',
      aliases: ['shivam', 'vishwashinnovation']
    },
    {
      name: 'Shubham',
      email: 'dishaj644@gmail.com.com',
      aliases: ['shubham', 'shubham indirepair']
    }
  ],

  VENDOR: 'TEST VENDOR',

  // Separate test properties

  PROP_ID: 'NJTEST_SPREADSHEET_ID',
  PROPERTY_PREFIX: 'NJTEST_',

  PHOTO_PARENT_PROPERTY: 'NJTEST_PHOTO_PARENT',
PHOTO_COMPANY_NAME: 'Newjaisa',

  PROCESS_LABEL: 'NJTEST_Processed',
  ACK_LABEL: 'NJTEST_Ack',

  RESPONSE_MARKER: 'NJTEST_FORM',
  MARKER_NAME: 'NJTEST',

  REQUIRE_APPROVAL: true,
  REQUIRE_SPARES: true,

  PHOTO_PARENT: 'NJ_TEST_PHOTOS',
  PHOTO_FOLDER_PREFIX: 'TEST-',

  PHOTO_SHARING: false,
  ALLOW_PUBLIC_PHOTO_LINKS: false,

  MAX_THREADS: 50,
  MAX_FORMS_PER_RUN: 20,

  DIAGNOSTIC_CASE_ID: '33809',

    // Monthly claim sheet (see ClaimSheet.gs).
  CLAIM: Object.freeze({
    MODE: 'AUTO',
    TO: ['disha.indirepair@gmail.com'],       // NewJaisa accounts people
    ALERT_TO: ['disha.indirepair@gmail.com'], // internal alerts only
    VISIT_CHARGE: 500,
    START_MONTH: '2026-12'
  }),


  COL: Object.freeze({

    TICKET: 3,         // C
    MODEL: 7,          // G
    SUBJECT: 17,       // Q
    MID: 18,           // R
    STATUS: 20,        // T
    ACK: 21,           // U
    ACK_AT: 25,
    COST: 26,
    SPARE: 27,
    SENT: 28,
    RECEIVED: 29,
    TECH: 30,
    CASE: 31,
    PHOTO_FOLDER: 32,
    QUANTITY: 24,
    VENDOR:23, QUOTATION: 22 // V

  })

});
