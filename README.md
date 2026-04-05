# ASP → .NET Migration Samples

> **Real-world before & after code snippets** demonstrating Classic ASP (VBScript) to ASP.NET Core (C#) migration patterns.  
> Prepared as part of a freelance work portfolio — covering the most common and critical migration scenarios.

---

## About This Repository

This repository showcases my approach to migrating legacy Classic ASP codebases to modern ASP.NET Core (.NET 8).  
Each example shows the **original ASP code** alongside its **clean .NET equivalent**, highlighting improvements in:

- Type safety & null handling
- Security (SQL injection, password hashing, XSS)
- Performance (async/await, connection pooling)
- Maintainability (separation of concerns, DI, model binding)

---

## Table of Contents

1. [Database Query — ADO → Entity Framework Core](#1-database-query--ado--entity-framework-core)
2. [Session Handling — ASP Session → Typed Session](#2-session-handling--asp-session--typed-session)
3. [Form POST — Request.Form → Model Binding](#3-form-post--requestform--model-binding)
4. [Authentication — Session Flag → Cookie Auth](#4-authentication--session-flag--cookie-auth)
5. [Error Handling — On Error Resume Next → Try/Catch](#5-error-handling--on-error-resume-next--trycatch)

---

## 1. Database Query — ADO → Entity Framework Core

**Problem with ASP:** Inline SQL strings, manual connection management, SQL injection risk, no type safety.  
**Solution in .NET:** EF Core with LINQ — typed queries, automatic connection pooling, zero SQL injection risk.

### ❌ Classic ASP (VBScript)

```vbscript
' ASP — raw ADO, inline SQL
Dim conn, rs, sql
Set conn = Server.CreateObject("ADODB.Connection")
conn.Open "DSN=MyDB;uid=sa;pwd=pass"

' SQL Injection risk — user input directly in query!
sql = "SELECT * FROM Users WHERE UserID=" & Request("id")

Set rs = conn.Execute(sql)

Do While Not rs.EOF
  Response.Write rs("UserName") & "<br>"
  rs.MoveNext
Loop

rs.Close : conn.Close
Set rs = Nothing
Set conn = Nothing
```

### ✅ ASP.NET Core + EF Core (C#)

```csharp
// Controller action — EF Core, type-safe, async
public async Task<IActionResult> GetUser(int id)
{
    var user = await _db.Users
        .Where(u => u.UserId == id)
        .FirstOrDefaultAsync();

    if (user == null)
        return NotFound();

    return Ok(user.UserName);
}

// No manual connection open/close
// No SQL injection risk — LINQ is parameterized automatically
// Fully async — no thread blocking
```

**Key improvements:**
- ✅ No SQL injection — LINQ generates parameterized queries
- ✅ Automatic connection pooling via `DbContext`
- ✅ Strongly typed `User` model — no string casting
- ✅ `async/await` — non-blocking, scales better under load

---

## 2. Session Handling — ASP Session → Typed Session

**Problem with ASP:** Everything stored as untyped strings. No null safety. Silent casting failures.  
**Solution in .NET:** Typed session helpers (`SetInt32`, `GetString`) with null-safe reads.

### ❌ Classic ASP (VBScript)

```vbscript
' Writing to session — everything is a string
Session("UserID")   = "42"
Session("UserName") = "Alice"
Session("IsAdmin")  = "true"

' Reading — manual casting, silent failures
Dim uid, name, isAdmin
uid     = CInt(Session("UserID"))          ' Crashes if empty
name    = Session("UserName")
isAdmin = (Session("IsAdmin") = "true")    ' String comparison for boolean
```

### ✅ ASP.NET Core (C#)

```csharp
// Writing — typed extension helpers
HttpContext.Session.SetInt32("UserID", 42);
HttpContext.Session.SetString("UserName", "Alice");
HttpContext.Session.SetString("IsAdmin", "true");

// Reading — null-safe, typed
int?    userId  = HttpContext.Session.GetInt32("UserID");
string? name    = HttpContext.Session.GetString("UserName");
bool    isAdmin = HttpContext.Session.GetString("IsAdmin") == "true";

// Even better: use Claims-based identity (see Section 4)
// Sessions are best kept minimal in .NET
```

**Key improvements:**
- ✅ Typed reads — no silent `CInt()` crash on null
- ✅ Nullable return types — forces null-check in consuming code
- ✅ Recommended to move to Claims identity for role/user data

---

## 3. Form POST — Request.Form → Model Binding

**Problem with ASP:** Manual field extraction, no validation framework, XSS risk, all strings.  
**Solution in .NET:** Model binding maps form fields to typed C# objects with attribute-based validation.

### ❌ Classic ASP (VBScript)

```vbscript
' Manual field extraction — no validation, no type safety
Dim name, email, age

name  = Trim(Request.Form("name"))
email = Trim(Request.Form("email"))
age   = CInt(Request.Form("age"))   ' Crashes if non-numeric

If name = "" Then
  Response.Write "Name is required"
  Response.End
End If

' No email format check
' No range validation
' No XSS protection — output directly to page
Response.Write "Hello " & name
```

### ✅ ASP.NET Core (C#)

```csharp
// Model with built-in validation attributes
public class UserModel
{
    [Required(ErrorMessage = "Name is required")]
    public string Name { get; set; }

    [Required]
    [EmailAddress(ErrorMessage = "Invalid email format")]
    public string Email { get; set; }

    [Range(1, 120, ErrorMessage = "Age must be between 1 and 120")]
    public int Age { get; set; }
}

// Controller — model bound and validated automatically
[HttpPost]
public IActionResult Submit(UserModel model)
{
    if (!ModelState.IsValid)
        return BadRequest(ModelState); // Returns all validation errors

    // model.Name is trimmed, typed, and XSS-safe via Razor encoding
    return Ok(new { message = $"Hello {model.Name}" });
}
```

**Key improvements:**
- ✅ Attribute-based validation — `[Required]`, `[EmailAddress]`, `[Range]`
- ✅ All fields strongly typed — no manual `CInt()` or `Trim()`
- ✅ Razor auto-encodes output — XSS protected by default
- ✅ `ModelState.IsValid` returns ALL errors at once, not one at a time

---

## 4. Authentication — Session Flag → Cookie Auth

**Problem with ASP:** Login state is a raw session string (easy to spoof). Passwords often stored in plain text. SQL injection in login queries.  
**Solution in .NET:** Signed authentication cookies, password hashing (BCrypt/PBKDF2), parameterized queries, Claims identity.

### ❌ Classic ASP (VBScript)

```vbscript
' Auth check — just a session string, easy to manipulate
If Session("LoggedIn") <> "yes" Then
  Response.Redirect "/login.asp"
  Response.End
End If

' Login — SQL injection + plain text password comparison!
sql = "SELECT * FROM Users WHERE " _
    & "Username='" & Request("user") & "' " _
    & "AND Password='" & Request("pass") & "'"

Set rs = conn.Execute(sql)

If Not rs.EOF Then
  Session("LoggedIn") = "yes"
  Session("UserName") = rs("Username")
End If
```

### ✅ ASP.NET Core (C#)

```csharp
// Login — hashed password check, signed cookie issued
[HttpPost]
public async Task<IActionResult> Login(LoginDto dto)
{
    // Parameterized query — no SQL injection
    var user = await _db.Users
        .FirstOrDefaultAsync(u => u.Username == dto.Username);

    if (user == null)
        return Unauthorized("Invalid credentials");

    // BCrypt hash comparison — passwords never stored plain text
    if (!BCrypt.Net.BCrypt.Verify(dto.Password, user.PasswordHash))
        return Unauthorized("Invalid credentials");

    // Build claims identity
    var claims = new List<Claim>
    {
        new Claim(ClaimTypes.Name, user.Username),
        new Claim(ClaimTypes.Role, user.IsAdmin ? "Admin" : "User"),
        new Claim("UserId", user.Id.ToString())
    };

    var identity  = new ClaimsIdentity(claims, CookieAuthenticationDefaults.AuthenticationScheme);
    var principal = new ClaimsPrincipal(identity);

    // Issue signed, encrypted authentication cookie
    await HttpContext.SignInAsync(principal);

    return Ok();
}

// Protecting a route — one attribute, no manual session check
[Authorize(Roles = "Admin")]
public IActionResult AdminDashboard() => View();
```

**Key improvements:**
- ✅ Password hashed with BCrypt — never stored or compared as plain text
- ✅ Cookie is signed & encrypted — cannot be spoofed by user
- ✅ `[Authorize]` attribute replaces manual session checks on every page
- ✅ Claims carry user role/data — no repeated DB lookups per request

---

## 5. Error Handling — On Error Resume Next → Try/Catch + Middleware

**Problem with ASP:** `On Error Resume Next` silently swallows errors. No stack traces. App continues in broken state.  
**Solution in .NET:** Structured exception handling, global error middleware, full logging with stack traces, user-friendly error pages.

### ❌ Classic ASP (VBScript)

```vbscript
' Errors silently ignored — the most dangerous ASP pattern
On Error Resume Next

conn.Open connectionString

If Err.Number <> 0 Then
  ' No logging, no stack trace, raw error shown to user
  Response.Write "DB Error: " & Err.Description
  Err.Clear
  ' App continues — now in a broken state
End If

On Error Goto 0

' No global handler
' No way to know which errors happened in production
' Users see raw error messages — potential info leak
```

### ✅ ASP.NET Core (C#)

```csharp
// Program.cs — global error middleware (configured once)
if (app.Environment.IsProduction())
{
    app.UseExceptionHandler("/Error");           // User sees friendly error page
    app.UseStatusCodePagesWithReRedirect("/Error/{0}");
}
else
{
    app.UseDeveloperExceptionPage();             // Full stack trace in development
}

// In a controller — structured, specific exception handling
[HttpGet("data")]
public async Task<IActionResult> GetData()
{
    try
    {
        var result = await _dataService.FetchAsync();
        return Ok(result);
    }
    catch (SqlException ex)
    {
        // Full stack trace logged — invisible to user
        _logger.LogError(ex, "Database error in GetData at {Time}", DateTime.UtcNow);
        return StatusCode(500, "Service temporarily unavailable");
    }
    catch (TimeoutException ex)
    {
        _logger.LogWarning(ex, "Timeout in GetData");
        return StatusCode(504, "Request timed out, please retry");
    }
}

// Global unhandled exception handler (catches anything missed)
// ErrorController.cs
[Route("/Error")]
public IActionResult Error()
{
    var feature = HttpContext.Features.Get<IExceptionHandlerFeature>();
    _logger.LogError(feature?.Error, "Unhandled exception");
    return Problem(title: "An unexpected error occurred", statusCode: 500);
}
```

**Key improvements:**
- ✅ Full stack traces logged to file/cloud — zero info visible to user
- ✅ App never continues in a broken state — exception propagates cleanly
- ✅ Environment-aware — developer sees full details, production user sees a safe page
- ✅ `ILogger` integrates with Serilog, Application Insights, ELK, etc.

---

## Migration Approach

When I take on an ASP → .NET migration project, I follow this structured process:

```
1. AUDIT        Inventory all .asp files, map DB calls, sessions, COM components
2. SETUP        Create .NET 8 project with clean architecture (MVC / Razor Pages)
3. MIGRATE      Module by module — ASP version stays live until each section passes
4. VALIDATE     Functional parity testing before each cutover
5. DOCUMENT     Inline XML docs + README so the team can maintain independently
```

---

## Tech Stack Used

| Layer | Technology |
|---|---|
| Framework | ASP.NET Core 8 (MVC / Razor Pages) |
| ORM | Entity Framework Core 8 |
| Auth | ASP.NET Core Cookie Authentication / JWT |
| Logging | Microsoft.Extensions.Logging + Serilog |
| Validation | Data Annotations + FluentValidation |
| Testing | xUnit + Moq |
| AI Tooling | Cursor (AI-assisted refactoring) |

---

## Contact

If you're working on an ASP → .NET migration and looking for an experienced freelance developer, feel free to reach out.

- 10+ years C# development
- 5+ years Classic ASP (VBScript) experience
- Active Cursor / AI-assisted workflow user

---

*These samples are original code written for portfolio demonstration purposes.*
