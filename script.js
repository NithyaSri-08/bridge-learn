
// BRIDGE LEARN - AI ASSISTANT

document.addEventListener("DOMContentLoaded", function () {

    const aiSection = document.getElementById("ai");

    if (aiSection) {

    aiSection.innerHTML = `
        <div class="bridge-ai">
            <div class="ai-heading">
                <h2>🤖 Bridge AI Assistant</h2>
                <p>Your Smart Learning Companion</p>
            </div>

            <div id="chatBox" class="chat-box">
                <div class="ai-message">
                    Hello! Welcome to Bridge AI.
                    How can I help you learn today?
                </div>
            </div>

            <div class="ai-input-area">
                <input
                    type="text"
                    id="userInput"
                    placeholder="Ask anything about your studies..."
                >

                <button id="sendBtn">Send ➤</button>
            </div>

            <p class="ai-note">
                Learn • Create • Grow
            </p>
        </div>
    `;

    const input = document.getElementById("userInput");
    const sendBtn = document.getElementById("sendBtn");
    const chatBox = document.getElementById("chatBox");

    function sendMessage() {

        const message = input.value.trim();

        if (message === "") return;

        const userMessage = document.createElement("div");
        userMessage.className = "user-message";
        userMessage.textContent = message;

        chatBox.appendChild(userMessage);

        input.value = "";

        const reply = document.createElement("div");
        reply.className = "ai-message";

        const question = message.toLowerCase();

        if (question.includes("hello") ||
            question.includes("hi")) {

            reply.textContent =
                "Hello! Welcome to Bridge Learn. How can I help you?";

        } else if (question.includes("html")) {

            reply.textContent =
                "HTML is used to create the structure of websites.";

        } else if (question.includes("css")) {

            reply.textContent =
                "CSS is used to style websites with colours, layouts and designs.";

        } else if (question.includes("javascript")) {

            reply.textContent =
                "JavaScript makes websites interactive and dynamic.";
            } else if (question.includes("assignment")) {

    const topic = message
        .replace(/assignment/ig, "")
        .replace(/\b(on|about|for)\b/ig, "")
        .trim();

    reply.textContent =
        "📚 Assignment Generator\n\n" +
        "Topic: " + (topic || "Your chosen topic") + "\n\n" +
        "1. Introduction\n" +
        "2. Objectives\n" +
        "3. Main Content\n" +
        "4. Advantages and Applications\n" +
        "5. Conclusion\n" +
        "6. References\n\n" +
        "Your assignment structure is ready!";
                    } else if (question.includes("ppt") ||
                   question.includes("powerpoint")) {

            const topic = message
                .replace(/ppt|powerpoint/ig, "")
                .replace(/\b(on|about|for|create|make)\b/ig, "")
                .trim();

            reply.textContent =
                "📊 PPT Generator\n\n" +
                "Topic: " + (topic || "Your chosen topic") + "\n\n" +
                "Slide 1: Title\n" +
                "Slide 2: Introduction\n" +
                "Slide 3: Definition\n" +
                "Slide 4: Main Concepts\n" +
                "Slide 5: Advantages\n" +
                "Slide 6: Applications\n" +
                "Slide 7: Conclusion\n" +
                "Slide 8: Thank You\n\n" +
                "Your PPT outline is ready!";
            const downloadBtn = document.createElement("button");
            downloadBtn.textContent = "⬇ Download PPT";

            downloadBtn.style.marginTop = "12px";

            downloadBtn.addEventListener("click", async function () {

                if (typeof PptxGenJS === "undefined") {
                    alert("PPT library not loaded. Refresh the page.");
                    return;
                }

                const pptx = new PptxGenJS();
                pptx.layout = "LAYOUT_WIDE";
                pptx.author = "Bridge Learn";

                const slides = [
                    ["Title", topic],
                    ["Introduction", "Introduction to " + topic],
                    ["Definition", "Understanding " + topic],
                    ["Main Concepts", "Important concepts of " + topic],
                    ["Advantages", "Benefits of " + topic],
                    ["Applications", "Applications of " + topic],
                    ["Conclusion", "Summary of " + topic],
                    ["Thank You", "Thank you!"]
                ];

                slides.forEach(function (item, index) {
                    const slide = pptx.addSlide();

                    slide.background = { color: "F5F8FF" };

                    slide.addText(item[0], {
                        x: 0.7, y: 0.5, w: 12, h: 0.8,
                        fontSize: 28,
                        bold: true,
                        color: "173B68"
                    });

                    slide.addText(item[1], {
                        x: 1, y: 2, w: 11, h: 2,
                        fontSize: 24,
                        align: "center",
                        color: "173B68"
                    });

                    slide.addText("Bridge Learn | " + (index + 1), {
                        x: 0.7, y: 6.8, w: 12, h: 0.3,
                        fontSize: 11,
                        color: "D6AE52"
                    });
                });

                await pptx.writeFile({
                    fileName: "BridgeLearn_Presentation.pptx"
                });
            });

            reply.appendChild(downloadBtn);
                    } else if (question.includes("word") ||
                   question.includes("docx")) {

            const topic = message
                .replace(/word|docx/ig, "")
                .replace(/\b(on|about|for|create|make)\b/ig, "")
                .trim() || "Student Assignment";

            reply.textContent =
                "📝 Word Document Generator\n\n" +
                "Topic: " + topic + "\n\n" +
                "Your Word document is ready!";

            const downloadBtn = document.createElement("button");
            downloadBtn.textContent = "⬇ Download Word";

            downloadBtn.addEventListener("click", async function () {

                if (typeof docx === "undefined") {
                    alert("Word library not loaded. Please refresh.");
                    return;
                }

                const documentFile = new docx.Document({
                    sections: [{
                        children: [
                            new docx.Paragraph({
                                text: "Bridge Learn",
                                heading: docx.HeadingLevel.TITLE
                            }),
                            new docx.Paragraph({
                                text: topic,
                                heading: docx.HeadingLevel.HEADING_1
                            }),
                            new docx.Paragraph({
                                text: "Introduction",
                                heading: docx.HeadingLevel.HEADING_2
                            }),
                            new docx.Paragraph(
                                "Introduction to " + topic
                            ),
                            new docx.Paragraph({
                                text: "Main Content",
                                heading: docx.HeadingLevel.HEADING_2
                            }),
                            new docx.Paragraph(
                                "Important information about " + topic
                            ),
                            new docx.Paragraph({
                                text: "Conclusion",
                                heading: docx.HeadingLevel.HEADING_2
                            }),
                            new docx.Paragraph(
                                "Summary of " + topic
                            )
                        ]
                    }]
                });

                const blob = await docx.Packer.toBlob(documentFile);

                const link = document.createElement("a");
                link.href = URL.createObjectURL(blob);
                link.download = "BridgeLearn_Document.docx";
                link.click();

                URL.revokeObjectURL(link.href);
            });

            reply.appendChild(downloadBtn);
                    } else if (question.includes("pdf")) {

            const topic = message
                .replace(/pdf/ig, "")
                .replace(/\b(on|about|for|create|make)\b/ig, "")
                .trim() || "Student Assignment";

            reply.textContent =
                "📄 PDF Generator\n\n" +
                "Topic: " + topic + "\n\n" +
                "Your PDF document is ready!";

            const downloadBtn = document.createElement("button");
            downloadBtn.textContent = "⬇ Download PDF";

            downloadBtn.style.marginTop = "12px";

            downloadBtn.addEventListener("click", function () {

                if (!window.jspdf || !window.jspdf.jsPDF) {
                    alert("PDF library not loaded. Please refresh.");
                    return;
                }

                const { jsPDF } = window.jspdf;
                const pdf = new jsPDF();

                pdf.setFontSize(22);
                pdf.setTextColor(23, 59, 104);
                pdf.text("Bridge Learn", 20, 25);

                pdf.setFontSize(18);
                pdf.text(topic, 20, 45);

                pdf.setFontSize(14);
                pdf.text("Introduction", 20, 65);

                pdf.setFontSize(12);
                pdf.text(
                    pdf.splitTextToSize(
                        "Introduction to " + topic,
                        170
                    ),
                    20,
                    78
                );

                pdf.setFontSize(14);
                pdf.text("Main Content", 20, 105);

                pdf.setFontSize(12);
                pdf.text(
                    pdf.splitTextToSize(
                        "Important information about " + topic,
                        170
                    ),
                    20,
                    118
                );

                pdf.setFontSize(14);
                pdf.text("Conclusion", 20, 145);

                pdf.setFontSize(12);
                pdf.text(
                    "Summary of " + topic,
                    20,
                    158
                );

                pdf.save("BridgeLearn_Document.pdf");
            });
        } else if (question.includes("excel") ||
                   question.includes("xlsx")) {

            const topic = message
                .replace(/excel|xlsx/ig, "")
                .replace(/\b(on|about|for|create|make)\b/ig, "")
                .trim() || "Student Data";

            reply.textContent =
                "📊 Excel Generator\n\n" +
                "Topic: " + topic + "\n\n" +
                "Your Excel file is ready!";

            const downloadBtn = document.createElement("button");
            downloadBtn.textContent = "⬇ Download Excel";
            downloadBtn.style.marginTop = "12px";

            downloadBtn.addEventListener("click", function () {

                if (typeof XLSX === "undefined") {
                    alert("Excel library not loaded. Please refresh.");
                    return;
                }

                const data = [
                    ["Bridge Learn"],
                    ["Topic", topic],
                    [],
                    ["Section", "Description"],
                    ["Introduction", "Introduction to " + topic],
                    ["Main Content", "Important information about " + topic],
                    ["Conclusion", "Summary of " + topic]
                ];

                const worksheet = XLSX.utils.aoa_to_sheet(data);

                const workbook = XLSX.utils.book_new();

                XLSX.utils.book_append_sheet(
                    workbook,
                    worksheet,
                    "Bridge Learn"
                );

                XLSX.writeFile(
                    workbook,
                    "BridgeLearn_Document.xlsx"
                );
            });

            reply.appendChild(downloadBtn);
        } else if (question.includes("study")) {

            reply.textContent =
                "Create a study timetable, learn one topic at a time and revise regularly!";

        } else {

            reply.textContent =
                "Thanks for your question! Bridge AI demo is ready. Real AI connection will be added in the next development stage.";
        }

        chatBox.appendChild(reply);

        chatBox.scrollTop = chatBox.scrollHeight;
    }

    sendBtn.addEventListener("click", sendMessage);

    input.addEventListener("keydown", function(event) {
        if (event.key === "Enter") {
            sendMessage();
        }
    });
        }
// BRIDGE LEARN LOGIN AND SIGN UP UI

const loginForm = document.getElementById("loginForm");
const loginTabs = document.querySelectorAll(".login-tabs button");

if (loginForm && loginTabs.length === 2) {
    

    const emailInput = loginForm.querySelector('input[type="email"]');
    const passwordInput = loginForm.querySelector('input[type="password"]');
    const submitButton = loginForm.querySelector('button[type="submit"]');

    let currentMode = "login";

    loginTabs[0].addEventListener("click", function () {
        currentMode = "login";
        submitButton.textContent = "Login";
        loginTabs[0].style.background = "#D6AE52";
        loginTabs[0].style.color = "#173B68";
        loginTabs[1].style.background = "#173B68";
        loginTabs[1].style.color = "white";
    });

    loginTabs[1].addEventListener("click", function () {
        currentMode = "signup";
        submitButton.textContent = "Create Account";
        loginTabs[1].style.background = "#D6AE52";
        loginTabs[1].style.color = "#173B68";
        loginTabs[0].style.background = "#173B68";
        loginTabs[0].style.color = "white";
    });

    loginForm.addEventListener("submit", function (event) {
        event.preventDefault();

        if (!emailInput.value || !passwordInput.value) {
            alert("Please fill all fields.");
            return;
        }

        alert(
            currentMode === "login"
                ? "Login demo is ready. Secure authentication will be added later."
                : "Sign Up demo is ready. Secure account creation will be added later."
        );
    });
}
        // BRIDGE LEARN FORGOT PASSWORD DEMO

const forgotPassword = document.getElementById("forgotPassword");

if (forgotPassword) {

    forgotPassword.addEventListener("click", function(event) {

        event.preventDefault();

        const email = document.querySelector(
            '#loginForm input[type="email"]'
        ).value;

        if (!email) {
            alert("Please enter your email address first.");
            return;
        }

        alert(
            "Password reset demo is ready. " +
            "Real email verification will be added later."
        );

    });
}
// SHOW / HIDE PASSWORD

const passwordInput = document.getElementById("loginPassword");
const togglePassword = document.getElementById("togglePassword");

if (passwordInput && togglePassword) {

    togglePassword.addEventListener("click", function() {

        if (passwordInput.type === "password") {
            passwordInput.type = "text";
            togglePassword.textContent = "Hide";
        } else {
            passwordInput.type = "password";
            togglePassword.textContent = "Show";
        }

    });

}
    // BRIDGE LEARN CONTACT FORM

const contactForm = document.getElementById("contactForm");

if (contactForm) {

    contactForm.addEventListener("submit", function(event) {

        event.preventDefault();

        const name = document.getElementById("contactName").value;

        alert(
            "Thank you, " + name +
            "! Your message demo is submitted successfully."
        );

        contactForm.reset();

    });

}

});


