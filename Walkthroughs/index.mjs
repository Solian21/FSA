import "dotenv/config";
import express from "express";
import path from "path";
import fs from "fs/promises";
import { fileURLToPath } from "url";
import session from "express-session";
import pg from "pg";
import { pickLowestRandom } from "./selection.mjs";

const { Pool } = pg;

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const DATA_FILE = path.join(__dirname, "data.json");
const TEMP_DATA_FILE = path.join(__dirname, "data.tmp.json");
const USE_LOCAL_DATA = process.env.USE_LOCAL_DATA === "true";
const DATABASE_URL = USE_LOCAL_DATA ? null : process.env.DATABASE_URL;
const dbPool = DATABASE_URL
  ? new Pool({
      connectionString: DATABASE_URL,
      // Render Postgres requires SSL for external connections.
      ssl: { rejectUnauthorized: false }
    })
  : null;
let databaseReady;

const SITE_PASSWORD = process.env.PASSWORD;
const SESSION_SECRET = process.env.SESSION_SECRET || "backup-secret";

if (!SITE_PASSWORD) {
  console.error("Missing PASSWORD in .env file");
  process.exit(1);
}

if (process.env.NODE_ENV === "production" && !dbPool) {
  console.error(
    "Missing DATABASE_URL. Production requires PostgreSQL so data is not lost on redeploy."
  );
  process.exit(1);
}

app.set("view engine", "ejs");
app.set("views", path.join(__dirname, "views"));

app.use(express.static(path.join(__dirname, "public")));
app.use(express.urlencoded({ extended: true }));
app.use(express.json());

app.set("trust proxy", 1);

app.use(
  session({
    secret: SESSION_SECRET,
    resave: false,
    saveUninitialized: false,
    cookie: {
      httpOnly: true,
      sameSite: "lax",
      secure: process.env.NODE_ENV === "production",
      maxAge: 1000 * 60 * 60 * 12
    }
  })
);

/*
|--------------------------------------------------------------------------
| Middleware and helper functions
|--------------------------------------------------------------------------
*/

function requireLogin(req, res, next) {
  if (req.session.loggedIn) {
    return next();
  }

  return res.redirect("/login");
}

function asyncHandler(routeHandler) {
  return function wrappedRouteHandler(req, res, next) {
    Promise.resolve(routeHandler(req, res, next)).catch(next);
  };
}

async function ensureDatabase() {
  if (!dbPool) {
    return;
  }

  if (!databaseReady) {
    databaseReady = dbPool.query(`
      CREATE TABLE IF NOT EXISTS walkthrough_data (
        id INTEGER PRIMARY KEY,
        data JSONB NOT NULL,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      )
    `);
  }

  await databaseReady;
}

async function readData() {
  let data;

  if (dbPool) {
    await ensureDatabase();

    const result = await dbPool.query(
      "SELECT data FROM walkthrough_data WHERE id = 1"
    );

    if (result.rows.length > 0) {
      data = result.rows[0].data;
    } else {
      const raw = await fs.readFile(DATA_FILE, "utf-8");
      data = JSON.parse(raw);
    }
  } else {
    const raw = await fs.readFile(DATA_FILE, "utf-8");
    data = JSON.parse(raw);
  }

  /*
   * Create default areas if this is an older data.json file.
   */
  if (!Array.isArray(data.areas)) {
    data.areas = [
      {
        id: 1,
        name: "Prom/NQ",
        peopleNeeded: 2,
        active: true
      },
      {
        id: 2,
        name: "Main",
        peopleNeeded: 2,
        active: true
      }
    ];
  }

  if (!Array.isArray(data.people)) {
    data.people = [];
  }

  if (!Array.isArray(data.assignmentHistory)) {
    data.assignmentHistory = [];
  }

  if (!Array.isArray(data.replacementHistory)) {
    data.replacementHistory = [];
  }

  if (data.lastAssignment === undefined) {
    data.lastAssignment = null;
  }

  /*
   * Normalize area data.
   */
  data.areas = data.areas
    .map(area => ({
      id: Number(area.id),
      name: String(area.name || "").trim(),
      peopleNeeded: Number(area.peopleNeeded),
      active: area.active !== false
    }))
    .filter(
      area =>
        Number.isInteger(area.id) &&
        area.id > 0 &&
        area.name &&
        Number.isInteger(area.peopleNeeded) &&
        area.peopleNeeded >= 1
    );

  /*
   * Normalize people and migrate old promCount/mainCount data.
   */
  data.people.forEach(person => {
    person.id = Number(person.id);
    person.name = String(person.name || "").trim();
    person.available = person.available !== false;

    if (
      !person.counts ||
      typeof person.counts !== "object" ||
      Array.isArray(person.counts)
    ) {
      person.counts = {};
    }

    const promArea = data.areas.find(area => area.name === "Prom/NQ");
    const mainArea = data.areas.find(area => area.name === "Main");

    if (
      promArea &&
      person.counts[promArea.id] === undefined &&
      Number.isInteger(person.promCount)
    ) {
      person.counts[promArea.id] = person.promCount;
    }

    if (
      mainArea &&
      person.counts[mainArea.id] === undefined &&
      Number.isInteger(person.mainCount)
    ) {
      person.counts[mainArea.id] = person.mainCount;
    }

    data.areas.forEach(area => {
      const count = Number(person.counts[area.id]);

      person.counts[area.id] =
        Number.isInteger(count) && count >= 0 ? count : 0;
    });

    delete person.promCount;
    delete person.mainCount;
  });

  /*
   * Convert an old Prom/Main assignment into the new groups format.
   */
  if (
    data.lastAssignment &&
    !Array.isArray(data.lastAssignment.groups) &&
    (Array.isArray(data.lastAssignment.prom) ||
      Array.isArray(data.lastAssignment.main))
  ) {
    const groups = [];

    const promArea = data.areas.find(area => area.name === "Prom/NQ");
    const mainArea = data.areas.find(area => area.name === "Main");

    if (promArea && Array.isArray(data.lastAssignment.prom)) {
      groups.push({
        areaId: promArea.id,
        areaName: promArea.name,
        people: data.lastAssignment.prom
      });
    }

    if (mainArea && Array.isArray(data.lastAssignment.main)) {
      groups.push({
        areaId: mainArea.id,
        areaName: mainArea.name,
        people: data.lastAssignment.main
      });
    }

    data.lastAssignment = {
      groups,
      date: data.lastAssignment.date || ""
    };
  }

  // Seed a newly-created database from the checked-in starter data once.
  if (dbPool) {
    const result = await dbPool.query(
      "SELECT 1 FROM walkthrough_data WHERE id = 1"
    );
    if (result.rows.length === 0) {
      await writeData(data);
    }
  }

  return data;
}

async function writeData(data) {
  const formattedData = JSON.stringify(data, null, 2);

  if (dbPool) {
    await ensureDatabase();
    const result = await dbPool.query(
      `INSERT INTO walkthrough_data (id, data, updated_at)
       VALUES (1, $1::jsonb, NOW())
       ON CONFLICT (id)
       DO UPDATE SET data = EXCLUDED.data, updated_at = NOW()
       RETURNING updated_at`,
      [formattedData]
    );

    if (result.rowCount !== 1) {
      throw new Error("The updated data was not written to PostgreSQL.");
    }

    return;
  }

  /*
   * Write to a temporary file first, then replace data.json.
   * This reduces the chance of data.json being left partially written.
   */
  await fs.writeFile(TEMP_DATA_FILE, formattedData, "utf-8");
  await fs.rename(TEMP_DATA_FILE, DATA_FILE);
}

function getLastAssignmentIds(data) {
  return new Set(
    (data.lastAssignment?.groups || []).flatMap(group =>
      (group.people || []).map(person => Number(person.id))
    )
  );
}

function renderHome(res, data, options = {}) {
  return res.render("home", {
    people: data.people,
    areas: data.areas,
    assignment: options.assignment ?? data.lastAssignment ?? null,
    latestReplacement:
      options.latestReplacement ?? data.replacementHistory.at(-1) ?? null,
    error: options.error ?? null
  });
}

function renderTeam(res, data, error = null) {
  return res.render("team", {
    people: data.people,
    areas: data.areas,
    error
  });
}

function renderFindSingle(
  res,
  data,
  {
    replacement = null,
    area = null,
    replacedPerson = null,
    error = null
  } = {}
) {
  return res.render("find-single", {
    people: data.people,
    areas: data.areas.filter(areaItem => areaItem.active),
    assignedGroups: data.lastAssignment?.groups || [],
    replacement,
    area,
    replacedPerson,
    error
  });
}

/*
|--------------------------------------------------------------------------
| Login routes
|--------------------------------------------------------------------------
*/

app.get("/login", (req, res) => {
  if (req.session.loggedIn) {
    return res.redirect("/");
  }

  return res.render("login", {
    error: null
  });
});

app.post("/login", (req, res) => {
  const password = req.body.password?.trim();

  if (password === SITE_PASSWORD) {
    req.session.loggedIn = true;
    return res.redirect("/");
  }

  return res.status(401).render("login", {
    error: "Incorrect password. Please try again."
  });
});

app.post("/logout", (req, res, next) => {
  req.session.destroy(error => {
    if (error) {
      return next(error);
    }

    res.clearCookie("connect.sid");
    return res.redirect("/login");
  });
});

/*
|--------------------------------------------------------------------------
| Home and assignment routes
|--------------------------------------------------------------------------
*/

app.get(
  "/",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    return renderHome(res, data);
  })
);

app.post(
  "/toggle",
  requireLogin,
  asyncHandler(async (req, res) => {
    const id = Number(req.body.id);
    const data = await readData();

    const person = data.people.find(personItem => personItem.id === id);

    if (person) {
      person.available = !person.available;
      await writeData(data);
    }

    return res.redirect("/");
  })
);

app.post(
  "/generate",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();

    const activeAreas = data.areas.filter(
      area => area.active && area.peopleNeeded > 0
    );

    if (activeAreas.length === 0) {
      return renderHome(res, data, {
        error:
          "There are no active areas. Go to Manage Areas and activate or add an area."
      });
    }

    const totalPeopleNeeded = activeAreas.reduce(
      (total, area) => total + area.peopleNeeded,
      0
    );

    const allAvailablePeople = data.people.filter(
      person => person.available
    );

    if (allAvailablePeople.length < totalPeopleNeeded) {
      return renderHome(res, data, {
        error:
          `The active areas require ${totalPeopleNeeded} people, ` +
          `but only ${allAvailablePeople.length} are available.`
      });
    }

    const previousIds = getLastAssignmentIds(data);

    /* Do not repeat the previous assignment when there are enough other
       available people to fill every slot. */
    const nonRecentPeople = allAvailablePeople.filter(
      person => !previousIds.has(person.id)
    );
    const availablePeople = nonRecentPeople.length >= totalPeopleNeeded
      ? nonRecentPeople
      : allAvailablePeople;

    const selectedIds = new Set();
    const groups = [];

    for (const area of activeAreas) {
      const candidates = availablePeople.filter(
        person => !selectedIds.has(person.id)
      );

      const selectedPeople = pickLowestRandom(
        candidates,
        area.id,
        area.peopleNeeded,
        previousIds
      );

      if (selectedPeople.length < area.peopleNeeded) {
        return renderHome(res, data, {
          error: `Not enough people could be selected for ${area.name}.`
        });
      }

      selectedPeople.forEach(person => {
        selectedIds.add(person.id);

        person.counts ??= {};
        person.counts[area.id] =
          (person.counts[area.id] ?? 0) + 1;
      });

      groups.push({
        areaId: area.id,
        areaName: area.name,
        people: selectedPeople.map(person => ({
          id: person.id,
          name: person.name
        }))
      });
    }

    const assignment = {
      groups,
      date: new Date().toLocaleDateString("en-US")
    };

    data.lastAssignment = assignment;
    data.assignmentHistory.push(assignment);

    await writeData(data);

    return renderHome(res, data, {
      assignment
    });
  })
);

/*
|--------------------------------------------------------------------------
| Single replacement routes
|--------------------------------------------------------------------------
*/

app.get(
  "/find-single",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    return renderFindSingle(res, data);
  })
);

app.post(
  "/find-single",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    const areaId = Number(req.body.areaId);
    const replacedPersonId = Number(req.body.replacedPersonId);

    const selectedArea = data.areas.find(
      area => area.id === areaId && area.active
    );

    if (!selectedArea) {
      return renderFindSingle(res, data, {
        error: "Please select a valid active area."
      });
    }

    const assignmentGroup = data.lastAssignment?.groups?.find(
      group => Number(group.areaId) === areaId
    );
    const replacedPerson = data.people.find(
      person => person.id === replacedPersonId
    );

    if (
      !assignmentGroup ||
      !replacedPerson ||
      !assignmentGroup.people.some(
        person => Number(person.id) === replacedPersonId
      )
    ) {
      return renderFindSingle(res, data, {
        area: selectedArea,
        error: "Choose the person currently assigned to that area."
      });
    }

    // Never select someone who is already assigned to this area.
    const availablePeople = data.people.filter(
      person =>
        person.available &&
        !assignmentGroup.people.some(
          assignedPerson => Number(assignedPerson.id) === person.id
        )
    );

    if (availablePeople.length === 0) {
      return renderFindSingle(res, data, {
        area: selectedArea,
        replacedPerson,
        error: "No available person can replace that assignment."
      });
    }

    const replacementGroup = pickLowestRandom(
      availablePeople,
      selectedArea.id,
      1,
      new Set(assignmentGroup.people.map(person => Number(person.id)))
    );

    const replacement = replacementGroup[0];

    if (!replacement) {
      return renderFindSingle(res, data, {
        area: selectedArea,
        replacedPerson,
        error: "A replacement could not be selected."
      });
    }

    replacedPerson.counts ??= {};
    replacedPerson.counts[selectedArea.id] = Math.max(
      0,
      (replacedPerson.counts[selectedArea.id] ?? 0) - 1
    );

    replacement.counts ??= {};
    replacement.counts[selectedArea.id] =
      (replacement.counts[selectedArea.id] ?? 0) + 1;

    assignmentGroup.people = assignmentGroup.people.map(person =>
      Number(person.id) === replacedPerson.id
        ? { id: replacement.id, name: replacement.name }
        : person
    );

    const replacementRecord = {
      areaId: selectedArea.id,
      areaName: selectedArea.name,
      replacedPerson: {
        id: replacedPerson.id,
        name: replacedPerson.name
      },
      person: {
        id: replacement.id,
        name: replacement.name
      },
      date: new Date().toLocaleDateString("en-US")
    };

    data.replacementHistory.push(replacementRecord);

    await writeData(data);

    return renderFindSingle(res, data, {
      replacement: replacementRecord.person,
      area: selectedArea,
      replacedPerson: replacementRecord.replacedPerson
    });
  })
);

/*
|--------------------------------------------------------------------------
| Reset route
|--------------------------------------------------------------------------
*/

app.post(
  "/reset",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();

    data.people.forEach(person => {
      person.counts = {};

      data.areas.forEach(area => {
        person.counts[area.id] = 0;
      });
    });

    data.lastAssignment = null;
    data.assignmentHistory = [];
    data.replacementHistory = [];

    await writeData(data);

    return res.redirect("/");
  })
);

/*
|--------------------------------------------------------------------------
| Team management routes
|--------------------------------------------------------------------------
*/

app.get(
  "/team",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    return renderTeam(res, data);
  })
);

app.post(
  "/team/add",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    const name = req.body.name?.trim();

    if (!name) {
      return renderTeam(res, data, "Name cannot be empty.");
    }

    const duplicateName = data.people.some(
      person => person.name.toLowerCase() === name.toLowerCase()
    );

    if (duplicateName) {
      return renderTeam(
        res,
        data,
        "A team member with that name already exists."
      );
    }

    const newId =
      data.people.length > 0
        ? Math.max(...data.people.map(person => person.id)) + 1
        : 1;

    const counts = {};

    data.areas.forEach(area => {
      counts[area.id] = 0;
    });

    data.people.push({
      id: newId,
      name,
      available: true,
      counts
    });

    await writeData(data);

    return res.redirect("/team");
  })
);

app.post(
  "/team/delete",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    const id = Number(req.body.id);

    data.people = data.people.filter(person => person.id !== id);

    await writeData(data);

    return res.redirect("/team");
  })
);

app.get(
  "/team/edit/:id",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    const id = Number(req.params.id);

    const person = data.people.find(
      personItem => personItem.id === id
    );

    if (!person) {
      return res.redirect("/team");
    }

    return res.render("edit-person", {
      person,
      areas: data.areas,
      error: null
    });
  })
);

app.post(
  "/team/edit/:id",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    const id = Number(req.params.id);

    const person = data.people.find(
      personItem => personItem.id === id
    );

    if (!person) {
      return res.redirect("/team");
    }

    const name = req.body.name?.trim();
    const available = req.body.available === "on";

    if (!name) {
      return res.render("edit-person", {
        person,
        areas: data.areas,
        error: "Name cannot be empty."
      });
    }

    const duplicateName = data.people.some(
      otherPerson =>
        otherPerson.id !== id &&
        otherPerson.name.toLowerCase() === name.toLowerCase()
    );

    if (duplicateName) {
      return res.render("edit-person", {
        person,
        areas: data.areas,
        error: "A team member with that name already exists."
      });
    }

    const updatedCounts = {};

    for (const area of data.areas) {
      /*
       * The edit-person form should name each input:
       * count_<area id>
       *
       * Examples:
       * count_1
       * count_2
       */
      const submittedCount = Number(req.body[`count_${area.id}`]);

      if (
        !Number.isInteger(submittedCount) ||
        submittedCount < 0
      ) {
        return res.render("edit-person", {
          person,
          areas: data.areas,
          error:
            `The ${area.name} count must be a non-negative whole number.`
        });
      }

      updatedCounts[area.id] = submittedCount;
    }

    person.name = name;
    person.available = available;
    person.counts = updatedCounts;

    await writeData(data);

    return res.redirect("/team");
  })
);

/*
|--------------------------------------------------------------------------
| Area management routes
|--------------------------------------------------------------------------
*/

app.get(
  "/areas",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();

    return res.render("areas", {
      areas: data.areas,
      error: null
    });
  })
);

app.post(
  "/areas/add",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();

    const name = req.body.name?.trim();
    const peopleNeeded = Number(req.body.peopleNeeded);

    if (!name) {
      return res.render("areas", {
        areas: data.areas,
        error: "Area name cannot be empty."
      });
    }

    if (
      !Number.isInteger(peopleNeeded) ||
      peopleNeeded < 1
    ) {
      return res.render("areas", {
        areas: data.areas,
        error:
          "People needed must be a whole number of at least 1."
      });
    }

    const duplicate = data.areas.some(
      area => area.name.toLowerCase() === name.toLowerCase()
    );

    if (duplicate) {
      return res.render("areas", {
        areas: data.areas,
        error: "An area with that name already exists."
      });
    }

    const newId =
      data.areas.length > 0
        ? Math.max(...data.areas.map(area => area.id)) + 1
        : 1;

    data.areas.push({
      id: newId,
      name,
      peopleNeeded,
      active: true
    });

    data.people.forEach(person => {
      person.counts ??= {};
      person.counts[newId] = 0;
    });

    await writeData(data);

    return res.redirect("/areas");
  })
);

app.get(
  "/areas/edit/:id",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    const id = Number(req.params.id);

    const area = data.areas.find(
      areaItem => areaItem.id === id
    );

    if (!area) {
      return res.redirect("/areas");
    }

    return res.render("edit-area", {
      area,
      error: null
    });
  })
);

app.post(
  "/areas/edit/:id",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    const id = Number(req.params.id);

    const area = data.areas.find(
      areaItem => areaItem.id === id
    );

    if (!area) {
      return res.redirect("/areas");
    }

    const name = req.body.name?.trim();
    const peopleNeeded = Number(req.body.peopleNeeded);
    const active = req.body.active === "on";

    if (!name) {
      return res.render("edit-area", {
        area,
        error: "Area name cannot be empty."
      });
    }

    if (
      !Number.isInteger(peopleNeeded) ||
      peopleNeeded < 1
    ) {
      return res.render("edit-area", {
        area,
        error:
          "People needed must be a whole number of at least 1."
      });
    }

    const duplicate = data.areas.some(
      otherArea =>
        otherArea.id !== id &&
        otherArea.name.toLowerCase() === name.toLowerCase()
    );

    if (duplicate) {
      return res.render("edit-area", {
        area,
        error: "An area with that name already exists."
      });
    }

    area.name = name;
    area.peopleNeeded = peopleNeeded;
    area.active = active;

    /*
     * Update the displayed name in the current assignment.
     */
    if (Array.isArray(data.lastAssignment?.groups)) {
      const assignmentGroup = data.lastAssignment.groups.find(
        group => Number(group.areaId) === id
      );

      if (assignmentGroup) {
        assignmentGroup.areaName = name;
      }
    }

    await writeData(data);

    return res.redirect("/areas");
  })
);

app.post(
  "/areas/delete",
  requireLogin,
  asyncHandler(async (req, res) => {
    const data = await readData();
    const id = Number(req.body.id);

    const areaExists = data.areas.some(area => area.id === id);

    if (!areaExists) {
      return res.redirect("/areas");
    }

    data.areas = data.areas.filter(area => area.id !== id);

    data.people.forEach(person => {
      if (person.counts) {
        delete person.counts[id];
      }
    });

    /*
     * Remove the deleted area from the current assignment.
     * Historical assignments remain unchanged.
     */
    if (Array.isArray(data.lastAssignment?.groups)) {
      data.lastAssignment.groups =
        data.lastAssignment.groups.filter(
          group => Number(group.areaId) !== id
        );

      if (data.lastAssignment.groups.length === 0) {
        data.lastAssignment = null;
      }
    }

    await writeData(data);

    return res.redirect("/areas");
  })
);

/*
|--------------------------------------------------------------------------
| Not found and error handling
|--------------------------------------------------------------------------
*/

app.use((req, res) => {
  res.status(404).send("Page not found.");
});

app.use((error, req, res, next) => {
  console.error(error);

  if (res.headersSent) {
    return next(error);
  }

  return res.status(500).send(
    "Something went wrong. Check the server console for details."
  );
});

/*
|--------------------------------------------------------------------------
| Start server
|--------------------------------------------------------------------------
*/

app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
  console.log(
    dbPool
      ? "Persistent storage: PostgreSQL"
      : "Persistent storage: local data.json"
  );
});
