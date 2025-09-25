// server/index.ts
import express2 from "express";

// server/routes.ts
import { createServer } from "http";
import multer from "multer";
import path2 from "path";
import fs2 from "fs";
import { randomUUID as randomUUID2 } from "crypto";

// server/storage.ts
import { randomUUID } from "crypto";
var MemStorage = class {
  users;
  contactSubmissions;
  jobApplications;
  constructor() {
    this.users = /* @__PURE__ */ new Map();
    this.contactSubmissions = /* @__PURE__ */ new Map();
    this.jobApplications = /* @__PURE__ */ new Map();
  }
  async getUser(id) {
    return this.users.get(id);
  }
  async getUserByUsername(username) {
    return Array.from(this.users.values()).find(
      (user) => user.username === username
    );
  }
  async createUser(insertUser) {
    const id = randomUUID();
    const user = { ...insertUser, id };
    this.users.set(id, user);
    return user;
  }
  async createContactSubmission(insertContact) {
    const id = randomUUID();
    const contactSubmission = {
      ...insertContact,
      email: insertContact.email || null,
      mobile: insertContact.mobile || null,
      company: insertContact.company || null,
      numberOfRooms: insertContact.numberOfRooms || null,
      city: insertContact.city || null,
      id,
      processed: false,
      createdAt: /* @__PURE__ */ new Date()
    };
    this.contactSubmissions.set(id, contactSubmission);
    return contactSubmission;
  }
  async getContactSubmissions() {
    return Array.from(this.contactSubmissions.values()).sort(
      (a, b) => (b.createdAt?.getTime() || 0) - (a.createdAt?.getTime() || 0)
    );
  }
  async createJobApplication(insertJobApplication) {
    const id = randomUUID();
    const jobApplication = {
      ...insertJobApplication,
      resumeFileName: insertJobApplication.resumeFileName || null,
      resumeFilePath: insertJobApplication.resumeFilePath || null,
      coverLetter: insertJobApplication.coverLetter || null,
      id,
      applicationDate: /* @__PURE__ */ new Date(),
      status: "pending"
    };
    this.jobApplications.set(id, jobApplication);
    return jobApplication;
  }
  async getJobApplications() {
    return Array.from(this.jobApplications.values()).sort(
      (a, b) => (b.applicationDate?.getTime() || 0) - (a.applicationDate?.getTime() || 0)
    );
  }
};
var storage = new MemStorage();

// shared/schema.ts
import { sql } from "drizzle-orm";
import { pgTable, text, varchar, timestamp, boolean } from "drizzle-orm/pg-core";
import { createInsertSchema } from "drizzle-zod";
import { z } from "zod";
var users = pgTable("users", {
  id: varchar("id").primaryKey().default(sql`gen_random_uuid()`),
  username: text("username").notNull().unique(),
  password: text("password").notNull()
});
var contactSubmissions = pgTable("contact_submissions", {
  id: varchar("id").primaryKey().default(sql`gen_random_uuid()`),
  firstName: text("first_name").notNull(),
  lastName: text("last_name").notNull(),
  email: text("email"),
  mobile: text("mobile"),
  company: text("company"),
  numberOfRooms: text("number_of_rooms"),
  city: text("city"),
  message: text("message").notNull(),
  processed: boolean("processed").default(false),
  createdAt: timestamp("created_at").defaultNow()
});
var jobApplications = pgTable("job_applications", {
  id: varchar("id").primaryKey().default(sql`gen_random_uuid()`),
  firstName: text("first_name").notNull(),
  lastName: text("last_name").notNull(),
  email: text("email").notNull(),
  phone: text("phone").notNull(),
  position: text("position").notNull(),
  resumeFileName: text("resume_file_name"),
  resumeFilePath: text("resume_file_path"),
  coverLetter: text("cover_letter"),
  applicationDate: timestamp("application_date").defaultNow(),
  status: text("status").default("pending")
});
var insertUserSchema = createInsertSchema(users).pick({
  username: true,
  password: true
});
var insertContactSchema = createInsertSchema(contactSubmissions).pick({
  firstName: true,
  lastName: true,
  email: true,
  mobile: true,
  company: true,
  numberOfRooms: true,
  city: true,
  message: true
}).extend({
  email: z.string().email("Please enter a valid email address").optional().or(z.literal("")),
  mobile: z.string().min(10, "Mobile number must be at least 10 digits").optional().or(z.literal("")),
  firstName: z.string().min(1, "First name is required"),
  lastName: z.string().min(1, "Last name is required"),
  numberOfRooms: z.string().min(1, "Number of rooms is required"),
  city: z.string().min(1, "City is required"),
  message: z.string().min(10, "Message must be at least 10 characters long")
}).refine(
  (data) => data.email || data.mobile,
  {
    message: "Either email or mobile number is required",
    path: ["email"]
  }
);
var insertJobApplicationSchema = createInsertSchema(jobApplications).pick({
  firstName: true,
  lastName: true,
  email: true,
  phone: true,
  position: true,
  resumeFileName: true,
  resumeFilePath: true,
  coverLetter: true
}).extend({
  firstName: z.string().min(1, "First name is required"),
  lastName: z.string().min(1, "Last name is required"),
  email: z.string().email("Please enter a valid email address"),
  phone: z.string().min(10, "Phone number must be at least 10 digits"),
  position: z.string().min(1, "Position is required"),
  resumeFileName: z.string().optional(),
  resumeFilePath: z.string().optional(),
  coverLetter: z.string().optional()
});

// server/routes.ts
import { z as z2 } from "zod";

// server/microsoft-email.ts
import { Client } from "@microsoft/microsoft-graph-client";
import fs from "fs";
import path from "path";
var connectionSettings;
async function getAccessToken() {
  if (connectionSettings && connectionSettings.settings.expires_at && new Date(connectionSettings.settings.expires_at).getTime() > Date.now()) {
    return connectionSettings.settings.access_token;
  }
  const hostname = process.env.REPLIT_CONNECTORS_HOSTNAME;
  const xReplitToken = process.env.REPL_IDENTITY ? "repl " + process.env.REPL_IDENTITY : process.env.WEB_REPL_RENEWAL ? "depl " + process.env.WEB_REPL_RENEWAL : null;
  if (!xReplitToken) {
    throw new Error("X_REPLIT_TOKEN not found for repl/depl");
  }
  connectionSettings = await fetch(
    "https://" + hostname + "/api/v2/connection?include_secrets=true&connector_names=outlook",
    {
      headers: {
        "Accept": "application/json",
        "X_REPLIT_TOKEN": xReplitToken
      }
    }
  ).then((res) => res.json()).then((data) => data.items?.[0]);
  const accessToken = connectionSettings?.settings?.access_token || connectionSettings.settings?.oauth?.credentials?.access_token;
  if (!connectionSettings || !accessToken) {
    throw new Error("Outlook not connected");
  }
  return accessToken;
}
async function getUncachableOutlookClient() {
  const accessToken = await getAccessToken();
  return Client.initWithMiddleware({
    authProvider: {
      getAccessToken: async () => accessToken
    }
  });
}
async function sendEmailViaMicrosoft(params) {
  try {
    const client = await getUncachableOutlookClient();
    const message = {
      subject: params.subject,
      body: {
        contentType: params.html ? "HTML" : "Text",
        content: params.html || params.text || ""
      },
      toRecipients: [
        {
          emailAddress: {
            address: params.to
          }
        }
      ]
    };
    await client.api("/me/sendMail").post({
      message
    });
    console.log(`Email sent successfully to ${params.to}`);
    return true;
  } catch (error) {
    console.error("Microsoft email error:", error);
    return false;
  }
}
function getMimeType(filename) {
  const ext = path.extname(filename).toLowerCase();
  switch (ext) {
    case ".pdf":
      return "application/pdf";
    case ".doc":
      return "application/msword";
    case ".docx":
      return "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    default:
      return "application/octet-stream";
  }
}
async function sendJobApplicationEmailViaMicrosoft(params) {
  try {
    const client = await getUncachableOutlookClient();
    const htmlContent = `
      <h2>New Job Application from HotelierHMS Website</h2>
      <div style="font-family: Arial, sans-serif; line-height: 1.6;">
        <h3>Applicant Information:</h3>
        <ul>
          <li><strong>Name:</strong> ${params.firstName} ${params.lastName}</li>
          <li><strong>Email:</strong> ${params.email}</li>
          <li><strong>Phone:</strong> ${params.phone}</li>
          <li><strong>Position:</strong> ${params.position}</li>
        </ul>
        
        ${params.coverLetter ? `
        <h3>Cover Letter:</h3>
        <p style="background: #f5f5f5; padding: 15px; border-left: 4px solid #007bff; white-space: pre-wrap;">
          ${params.coverLetter}
        </p>
        ` : ""}
        
        ${params.resumeFileName ? `
        <h3>Resume:</h3>
        <p>Resume file attached: <strong>${params.resumeFileName}</strong></p>
        ` : "<p><em>No resume file attached.</em></p>"}
        
        <p><em>This job application was submitted through the HotelierHMS website careers page.</em></p>
      </div>
    `;
    const textContent = `
New Job Application from HotelierHMS Website

Applicant Information:
- Name: ${params.firstName} ${params.lastName}
- Email: ${params.email}
- Phone: ${params.phone}
- Position: ${params.position}

${params.coverLetter ? `Cover Letter:
${params.coverLetter}

` : ""}
${params.resumeFileName ? `Resume: ${params.resumeFileName} (attached)` : "No resume file attached."}

This job application was submitted through the HotelierHMS website careers page.
    `;
    const message = {
      subject: `New Job Application: ${params.position} - ${params.firstName} ${params.lastName}`,
      body: {
        contentType: "HTML",
        content: htmlContent
      },
      toRecipients: [
        {
          emailAddress: {
            address: "senthil@microgenn.com"
          }
        }
      ]
    };
    if (params.resumeFilePath && params.resumeFileName && fs.existsSync(params.resumeFilePath)) {
      try {
        const fileBuffer = fs.readFileSync(params.resumeFilePath);
        const base64Content = fileBuffer.toString("base64");
        message.attachments = [
          {
            "@odata.type": "#microsoft.graph.fileAttachment",
            name: params.resumeFileName,
            contentType: getMimeType(params.resumeFileName),
            contentBytes: base64Content,
            size: fileBuffer.length
          }
        ];
        console.log(`Resume file attached: ${params.resumeFileName} (${fileBuffer.length} bytes)`);
      } catch (fileError) {
        console.error("Error reading resume file:", fileError);
      }
    }
    await client.api("/me/sendMail").post({
      message
    });
    console.log(`Job application email sent successfully for ${params.firstName} ${params.lastName} - ${params.position}`);
    return true;
  } catch (error) {
    console.error("Microsoft job application email error:", error);
    return false;
  }
}
async function sendDemoRequestEmailViaMicrosoft(params) {
  const contactInfo = [];
  if (params.email) contactInfo.push(`Email: ${params.email}`);
  if (params.mobile) contactInfo.push(`Mobile: ${params.mobile}`);
  const htmlContent = `
    <h2>New Demo Request from HotelierHMS Website</h2>
    <div style="font-family: Arial, sans-serif; line-height: 1.6;">
      <h3>Contact Information:</h3>
      <ul>
        <li><strong>Name:</strong> ${params.firstName} ${params.lastName}</li>
        ${contactInfo.map((info) => `<li><strong>${info}</strong></li>`).join("")}
        ${params.company ? `<li><strong>Company:</strong> ${params.company}</li>` : ""}
        ${params.numberOfRooms ? `<li><strong>Number of Rooms:</strong> ${params.numberOfRooms}</li>` : ""}
        ${params.city ? `<li><strong>City:</strong> ${params.city}</li>` : ""}
      </ul>
      
      <h3>Message:</h3>
      <p style="background: #f5f5f5; padding: 15px; border-left: 4px solid #007bff;">
        ${params.message}
      </p>
      
      <p><em>This demo request was submitted through the HotelierHMS website contact form.</em></p>
    </div>
  `;
  const textContent = `
New Demo Request from HotelierHMS Website

Contact Information:
- Name: ${params.firstName} ${params.lastName}
${contactInfo.join("\n")}
${params.company ? `- Company: ${params.company}` : ""}
${params.numberOfRooms ? `- Number of Rooms: ${params.numberOfRooms}` : ""}
${params.city ? `- City: ${params.city}` : ""}

Message:
${params.message}

This demo request was submitted through the HotelierHMS website contact form.
  `;
  return await sendEmailViaMicrosoft({
    to: "senthil@microgenn.com",
    from: "senthil@microgenn.com",
    // Using Microsoft account
    subject: `New Demo Request from ${params.firstName} ${params.lastName}${params.company ? ` - ${params.company}` : ""}`,
    text: textContent,
    html: htmlContent
  });
}

// server/routes.ts
var verifyFileContent = async (filePath, mimeType) => {
  try {
    const buffer = fs2.readFileSync(filePath);
    const first4Bytes = buffer.slice(0, 4);
    if (mimeType === "application/pdf") {
      return buffer.slice(0, 4).toString("ascii") === "%PDF";
    } else if (mimeType === "application/msword" || mimeType === "application/vnd.openxmlformats-officedocument.wordprocessingml.document") {
      const docHeader = Buffer.from([208, 207, 17, 224]);
      const zipHeader = Buffer.from([80, 75]);
      return first4Bytes.equals(docHeader) || buffer.slice(0, 2).equals(zipHeader);
    }
    return true;
  } catch (error) {
    console.error("Error verifying file content:", error);
    return false;
  }
};
var enhancedFileFilter = (req, file, cb) => {
  const allowedExtensions = [".pdf", ".doc", ".docx"];
  const allowedMimeTypes = [
    "application/pdf",
    "application/msword",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  ];
  const fileExtension = path2.extname(file.originalname).toLowerCase();
  if (!allowedExtensions.includes(fileExtension)) {
    cb(new Error("Invalid file type. Only PDF, DOC, and DOCX files are allowed."));
    return;
  }
  if (!allowedMimeTypes.includes(file.mimetype)) {
    cb(new Error("Invalid file type. MIME type does not match allowed formats."));
    return;
  }
  cb(null, true);
};
var resumeStorage = multer.diskStorage({
  destination: (req, file, cb) => {
    const uploadDir = path2.join(__dirname, "uploads", "resumes");
    if (!fs2.existsSync(uploadDir)) {
      fs2.mkdirSync(uploadDir, { recursive: true });
    }
    cb(null, uploadDir);
  },
  filename: (req, file, cb) => {
    const uniqueSuffix = `${randomUUID2()}-${Date.now()}`;
    const extension = path2.extname(file.originalname);
    cb(null, `resume-${uniqueSuffix}${extension}`);
  }
});
var resumeUpload = multer({
  storage: resumeStorage,
  limits: {
    fileSize: 5 * 1024 * 1024,
    // 5MB limit
    files: 1,
    // Only allow 1 file
    fields: 10
    // Limit number of fields
  },
  fileFilter: enhancedFileFilter
});
var handleFileUpload = (req, res, next) => {
  resumeUpload.single("resume")(req, res, (err) => {
    if (err) {
      if (req.file && fs2.existsSync(req.file.path)) {
        try {
          fs2.unlinkSync(req.file.path);
        } catch (deleteError) {
          console.error("Error deleting file after upload error:", deleteError);
        }
      }
      if (err instanceof multer.MulterError) {
        if (err.code === "LIMIT_FILE_SIZE") {
          return res.status(400).json({
            message: "File too large. Please upload a file smaller than 5MB."
          });
        } else if (err.code === "LIMIT_FILE_COUNT") {
          return res.status(400).json({
            message: "Too many files. Please upload only one resume."
          });
        } else {
          return res.status(400).json({
            message: `File upload error: ${err.message}`
          });
        }
      } else {
        return res.status(400).json({
          message: err.message || "File upload failed"
        });
      }
    }
    next();
  });
};
async function registerRoutes(app2) {
  app2.post("/api/contact", async (req, res) => {
    try {
      const validatedData = insertContactSchema.parse(req.body);
      const contactSubmission = await storage.createContactSubmission(validatedData);
      try {
        const emailSent = await sendDemoRequestEmailViaMicrosoft({
          firstName: validatedData.firstName,
          lastName: validatedData.lastName,
          email: validatedData.email || null,
          mobile: validatedData.mobile || null,
          company: validatedData.company || null,
          numberOfRooms: validatedData.numberOfRooms || null,
          city: validatedData.city || null,
          message: validatedData.message
        });
        if (emailSent) {
          console.log("Demo request email sent successfully via Microsoft");
        } else {
          console.log("Demo request received - Microsoft email integration pending");
        }
      } catch (emailError) {
        console.error("Failed to send demo request email via Microsoft:", emailError);
      }
      res.status(201).json({
        message: "Demo request submitted successfully. We will get back to you soon!",
        id: contactSubmission.id
      });
    } catch (error) {
      if (error instanceof z2.ZodError) {
        res.status(400).json({
          message: "Validation error",
          errors: error.errors
        });
      } else {
        console.error("Error creating contact submission:", error);
        res.status(500).json({
          message: "Internal server error. Please try again later."
        });
      }
    }
  });
  app2.get("/api/contact", async (req, res) => {
    try {
      const submissions = await storage.getContactSubmissions();
      res.json(submissions);
    } catch (error) {
      console.error("Error fetching contact submissions:", error);
      res.status(500).json({
        message: "Internal server error"
      });
    }
  });
  app2.post("/api/job-applications", handleFileUpload, async (req, res) => {
    try {
      const formData = {
        firstName: req.body.firstName,
        lastName: req.body.lastName,
        email: req.body.email,
        phone: req.body.phone,
        position: req.body.position,
        coverLetter: req.body.coverLetter || void 0,
        resumeFileName: req.file?.originalname || void 0,
        resumeFilePath: req.file?.path || void 0
      };
      if (req.file) {
        const isValidContent = await verifyFileContent(req.file.path, req.file.mimetype);
        if (!isValidContent) {
          try {
            fs2.unlinkSync(req.file.path);
          } catch (deleteError) {
            console.error("Error deleting invalid file:", deleteError);
          }
          return res.status(400).json({
            message: "File content does not match the expected format. Please upload a valid PDF, DOC, or DOCX file."
          });
        }
      }
      const validatedData = insertJobApplicationSchema.parse(formData);
      const jobApplication = await storage.createJobApplication(validatedData);
      try {
        const emailSent = await sendJobApplicationEmailViaMicrosoft({
          firstName: validatedData.firstName,
          lastName: validatedData.lastName,
          email: validatedData.email,
          phone: validatedData.phone,
          position: validatedData.position,
          resumeFileName: validatedData.resumeFileName || null,
          resumeFilePath: validatedData.resumeFilePath || null,
          coverLetter: validatedData.coverLetter || null
        });
        if (emailSent) {
          console.log(`Job application email sent successfully for ${validatedData.firstName} ${validatedData.lastName} - ${validatedData.position}`);
        } else {
          console.log(`Job application received for ${validatedData.firstName} ${validatedData.lastName} - Microsoft email integration pending`);
        }
      } catch (emailError) {
        console.error("Failed to send job application email via Microsoft:", emailError);
      }
      res.status(201).json({
        message: "Job application submitted successfully. We will review your application and get back to you soon!",
        id: jobApplication.id
      });
    } catch (error) {
      if (req.file && req.file.path) {
        try {
          if (fs2.existsSync(req.file.path)) {
            fs2.unlinkSync(req.file.path);
            console.log(`Cleaned up uploaded file: ${req.file.path}`);
          }
        } catch (deleteError) {
          console.error("Error deleting uploaded file:", deleteError);
        }
      }
      if (error instanceof z2.ZodError) {
        res.status(400).json({
          message: "Validation error",
          errors: error.errors
        });
      } else {
        console.error("Error creating job application:", error);
        res.status(500).json({
          message: "Internal server error. Please try again later."
        });
      }
    }
  });
  app2.get("/api/job-applications", async (req, res) => {
    try {
      const applications = await storage.getJobApplications();
      res.json(applications);
    } catch (error) {
      console.error("Error fetching job applications:", error);
      res.status(500).json({
        message: "Internal server error"
      });
    }
  });
  const httpServer = createServer(app2);
  return httpServer;
}

// server/vite.ts
import express from "express";
import fs3 from "fs";
import path4 from "path";
import { createServer as createViteServer, createLogger } from "vite";

// vite.config.ts
import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import path3 from "path";
import runtimeErrorOverlay from "@replit/vite-plugin-runtime-error-modal";
var vite_config_default = defineConfig({
  plugins: [
    react(),
    runtimeErrorOverlay(),
    ...process.env.NODE_ENV !== "production" && process.env.REPL_ID !== void 0 ? [
      await import("@replit/vite-plugin-cartographer").then(
        (m) => m.cartographer()
      )
    ] : []
  ],
  resolve: {
    alias: {
      "@": path3.resolve(import.meta.dirname, "client", "src"),
      "@shared": path3.resolve(import.meta.dirname, "shared"),
      "@assets": path3.resolve(import.meta.dirname, "attached_assets")
    }
  },
  root: path3.resolve(import.meta.dirname, "client"),
  build: {
    outDir: path3.resolve(import.meta.dirname, "dist/public"),
    emptyOutDir: true
  },
  server: {
    fs: {
      strict: true,
      deny: ["**/.*"]
    }
  }
});

// server/vite.ts
 
 
 
import { fileURLToPath } from "url";
import { nanoid } from "nanoid";
 
// Get current directory
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

function log(message, source = "express") {
  const formattedTime = new Date().toLocaleTimeString("en-US", {
    hour: "numeric",
    minute: "2-digit",
    second: "2-digit",
    hour12: true
  });
  console.log(`${formattedTime} [${source}] ${message}`);
}

async function setupVite(app, server) {
  const vite = await createViteServer({
    server: { middlewareMode: true, hmr: { server }, allowedHosts: true },
    appType: "custom"
  });

  app.use(vite.middlewares);

  app.use("*", async (req, res, next) => {
    try {
      const clientTemplate = path.resolve(__dirname, "public", "index.html");
      let template = await fs.promises.readFile(clientTemplate, "utf-8");
      template = template.replace(
        `src="/src/main.tsx"`,
        `src="/src/main.tsx?v=${nanoid()}"`
      );
      const page = await vite.transformIndexHtml(req.originalUrl, template);
      res.status(200).set({ "Content-Type": "text/html" }).end(page);
    } catch (e) {
      vite.ssrFixStacktrace(e);
      next(e);
    }
  });
}

function serveStatic(app) {
  const distPath = path.resolve(__dirname, "public");
  if (!fs.existsSync(distPath)) {
    throw new Error(`Could not find the build directory: ${distPath}`);
  }
  app.use(express.static(distPath));
  app.use("*", (_req, res) => {
    res.sendFile(path.resolve(distPath, "index.html"));
  });
}

export { setupVite, serveStatic, log };


// server/index.ts
var app = express2();
app.use(express2.json());
app.use(express2.urlencoded({ extended: false }));
app.use((req, res, next) => {
  const start = Date.now();
  const path5 = req.path;
  let capturedJsonResponse = void 0;
  const originalResJson = res.json;
  res.json = function(bodyJson, ...args) {
    capturedJsonResponse = bodyJson;
    return originalResJson.apply(res, [bodyJson, ...args]);
  };
  res.on("finish", () => {
    const duration = Date.now() - start;
    if (path5.startsWith("/api")) {
      let logLine = `${req.method} ${path5} ${res.statusCode} in ${duration}ms`;
      if (capturedJsonResponse) {
        logLine += ` :: ${JSON.stringify(capturedJsonResponse)}`;
      }
      if (logLine.length > 80) {
        logLine = logLine.slice(0, 79) + "\u2026";
      }
      log(logLine);
    }
  });
  next();
});
(async () => {
  const server = await registerRoutes(app);
  app.use((err, _req, res, _next) => {
    const status = err.status || err.statusCode || 500;
    const message = err.message || "Internal Server Error";
    res.status(status).json({ message });
    throw err;
  });
  if (app.get("env") === "development") {
    await setupVite(app, server);
  } else {
    serveStatic(app);
  }
  const port = parseInt(process.env.PORT || "5000", 10);
server.listen(port, "localhost", () => {
  log(`serving on port ${port}`);
});

})();
