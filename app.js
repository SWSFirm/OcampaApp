// ==========================================================================
// Ocampa Web Application Logic
// ==========================================================================

document.addEventListener("DOMContentLoaded", () => {
    // Destructure required classes from global docx object
    const {
        Document,
        Packer,
        Paragraph,
        TextRun,
        Table,
        TableRow,
        TableCell,
        WidthType,
        BorderStyle,
        AlignmentType,
        ImageRun,
        Header,
        Footer
    } = window.docx || {};

    // Initial business profiles (seeded if local storage is empty)
    const defaultBusinesses = [
        {
            id: "biz-westwood",
            name: "Westwood Corporation LLC",
            phone1: "+1 555-0199",
            phone2: "+1 555-0122",
            email: "billing@westwood.com",
            address: "1024 Enterprise Way, Suite 400, Redwood City, CA 94063",
            logoType: "preset",
            logoPreset: "🏢",
            logoCustom: null
        },
        {
            id: "biz-ncorp",
            name: "N Corp International",
            phone1: "+1 415-555-2677",
            phone2: "",
            email: "support@ncorp.io",
            address: "88 Market St, Level 21, San Francisco, CA 94103",
            logoType: "preset",
            logoPreset: "🌐",
            logoCustom: null
        }
    ];

    // Presets definitions
    const presetLogos = [
        { icon: "🏢", label: "Corporate" },
        { icon: "⚡", label: "Energy" },
        { icon: "🍃", label: "Eco" },
        { icon: "🌐", label: "Global" }
    ];

    // App State
    let businesses = JSON.parse(localStorage.getItem("ocampa_businesses")) || defaultBusinesses;
    let activeBusinessId = localStorage.getItem("ocampa_active_biz_id") || businesses[0].id;
    let selectedTemplate = localStorage.getItem("ocampa_template") || "modern";
    let selectedPresetLogoIndex = 0; // Default to first preset logo

    // DOM Elements
    const businessListContainer = document.getElementById("business-list");
    const businessForm = document.getElementById("business-form");
    const btnAddBusiness = document.getElementById("btn-add-business");
    const selectedProfileBadge = document.getElementById("selected-profile-badge");
    const presetLogosContainer = document.getElementById("preset-logos-container");
    
    // Form Inputs
    const inputName = document.getElementById("input-name");
    const inputPhone1 = document.getElementById("input-phone1");
    const inputPhone2 = document.getElementById("input-phone2");
    const inputEmail = document.getElementById("input-email");
    const inputAddress = document.getElementById("input-address");
    const inputLogoFile = document.getElementById("input-logo-file");
    const logoPreviewBadge = document.getElementById("logo-preview-badge");
    const btnRemoveLogo = document.getElementById("btn-remove-logo");

    // Preview Areas
    const previewHeader = document.getElementById("letterhead-header");
    const previewFooter = document.getElementById("letterhead-footer");
    
    // Actions
    const btnExport = document.getElementById("btn-export");
    const templateOptions = document.querySelectorAll(".template-option");

    // ==========================================================================
    // Core Functions: Render & State Sync
    // ==========================================================================

    function saveState() {
        localStorage.setItem("ocampa_businesses", JSON.stringify(businesses));
        localStorage.setItem("ocampa_active_biz_id", activeBusinessId);
        localStorage.setItem("ocampa_template", selectedTemplate);
    }

    // Render registry list on left
    function renderBusinessList() {
        businessListContainer.innerHTML = "";
        
        businesses.forEach(biz => {
            const isActive = biz.id === activeBusinessId;
            const item = document.createElement("div");
            item.className = `business-item ${isActive ? "active" : ""}`;
            item.dataset.id = biz.id;
            
            // Get first letter for avatar if no custom logo, or use preset
            const logoDisplay = biz.logoType === "preset" ? biz.logoPreset : "📷";
            
            item.innerHTML = `
                <div class="biz-info">
                    <div class="biz-avatar">${logoDisplay}</div>
                    <div class="biz-details">
                        <span class="biz-name">${escapeHTML(biz.name)}</span>
                        <span class="biz-desc">${escapeHTML(biz.email)}</span>
                    </div>
                </div>
                <button class="btn-delete-biz" title="Delete Profile" data-id="${biz.id}">
                    <i data-lucide="trash-2"></i>
                </button>
            `;
            
            // Selection event
            item.addEventListener("click", (e) => {
                if (e.target.closest(".btn-delete-biz")) return; // Skip if delete clicked
                selectBusiness(biz.id);
            });
            
            // Delete event
            const deleteBtn = item.querySelector(".btn-delete-biz");
            deleteBtn.addEventListener("click", (e) => {
                e.stopPropagation();
                deleteBusiness(biz.id);
            });

            businessListContainer.appendChild(item);
        });

        // Reinitialize dynamic Lucide icons inside list
        lucide.createIcons();
    }

    // Set selected active profile and populate forms
    function selectBusiness(id) {
        activeBusinessId = id;
        const biz = businesses.find(b => b.id === id);
        if (!biz) return;

        selectedProfileBadge.textContent = biz.name.length > 15 ? biz.name.substring(0, 15) + "..." : biz.name;
        
        // Populate inputs
        inputName.value = biz.name;
        inputPhone1.value = biz.phone1;
        inputPhone2.value = biz.phone2 || "";
        inputEmail.value = biz.email;
        inputAddress.value = biz.address;
        
        // Handle logo state
        if (biz.logoType === "custom" && biz.logoCustom) {
            logoPreviewBadge.classList.remove("hidden");
            // Deactivate presets styling
            document.querySelectorAll(".preset-logo-btn").forEach(btn => btn.classList.remove("active"));
        } else {
            logoPreviewBadge.classList.add("hidden");
            // Reactivate preset selection
            const presetBtnIndex = presetLogos.findIndex(p => p.icon === biz.logoPreset);
            if (presetBtnIndex !== -1) {
                selectedPresetLogoIndex = presetBtnIndex;
                updatePresetLogoUI();
            }
        }

        saveState();
        renderBusinessList();
        updatePreview();
    }

    // Preset Logos Setup
    function renderPresetLogos() {
        presetLogosContainer.innerHTML = "";
        presetLogos.forEach((logo, index) => {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = `preset-logo-btn ${index === selectedPresetLogoIndex ? "active" : ""}`;
            btn.textContent = logo.icon;
            btn.title = logo.label;
            
            btn.addEventListener("click", () => {
                selectedPresetLogoIndex = index;
                const activeBiz = businesses.find(b => b.id === activeBusinessId);
                if (activeBiz) {
                    activeBiz.logoType = "preset";
                    activeBiz.logoPreset = logo.icon;
                    activeBiz.logoCustom = null;
                    logoPreviewBadge.classList.add("hidden");
                    inputLogoFile.value = ""; // Clear file selector
                    
                    saveState();
                    updatePresetLogoUI();
                    renderBusinessList();
                    updatePreview();
                }
            });
            presetLogosContainer.appendChild(btn);
        });
    }

    function updatePresetLogoUI() {
        const btns = presetLogosContainer.querySelectorAll(".preset-logo-btn");
        btns.forEach((btn, index) => {
            if (index === selectedPresetLogoIndex) {
                btn.classList.add("active");
            } else {
                btn.classList.remove("active");
            }
        });
    }

    // Live HTML preview matching active templates
    function updatePreview() {
        const biz = businesses.find(b => b.id === activeBusinessId);
        if (!biz) return;

        // Clear header/footer content first
        previewHeader.innerHTML = "";
        previewFooter.innerHTML = "";
        previewFooter.style.display = "none"; // Hide bottom footer container unless selected style needs it
        
        const logoHTML = biz.logoType === "custom" && biz.logoCustom
            ? `<img class="preview-logo-img" src="${biz.logoCustom}" alt="Logo">`
            : `<div class="preview-logo-placeholder">${biz.logoPreset || "🏢"}</div>`;

        const phoneString = biz.phone2 ? `${biz.phone1} | ${biz.phone2}` : biz.phone1;

        if (selectedTemplate === "modern") {
            previewHeader.innerHTML = `
                <div class="modern-header">
                    <div class="modern-left">
                        ${logoHTML}
                        <div class="modern-title">${escapeHTML(biz.name)}</div>
                    </div>
                    <div class="modern-right-info">
                        <div><i data-lucide="map-pin" style="width:11px;height:11px;display:inline;"></i> ${escapeHTML(biz.address)}</div>
                        <div><i data-lucide="phone" style="width:11px;height:11px;display:inline;"></i> ${escapeHTML(phoneString)}</div>
                        <div><i data-lucide="mail" style="width:11px;height:11px;display:inline;"></i> ${escapeHTML(biz.email)}</div>
                    </div>
                </div>
            `;
        } 
        else if (selectedTemplate === "minimalist") {
            previewHeader.innerHTML = `
                <div class="minimalist-header">
                    <div class="minimalist-logo-container">${logoHTML}</div>
                    <div class="minimalist-title">${escapeHTML(biz.name).toUpperCase()}</div>
                    <div class="minimalist-contact">
                        <span>${escapeHTML(biz.address)}</span>
                        <span>${escapeHTML(phoneString)}</span>
                        <span>${escapeHTML(biz.email)}</span>
                    </div>
                </div>
            `;
        } 
        else if (selectedTemplate === "split") {
            previewHeader.innerHTML = `
                <div class="split-header">
                    <div class="split-left">
                        ${logoHTML}
                        <div class="modern-title" style="margin-top:5px;">${escapeHTML(biz.name)}</div>
                    </div>
                    <div class="split-right">
                        <div style="font-weight:600;color:var(--color-dark);margin-bottom:4px;">CONTACT DETAILS</div>
                        <div>Address: ${escapeHTML(biz.address)}</div>
                        <div>Phone: ${escapeHTML(phoneString)}</div>
                        <div>Email: ${escapeHTML(biz.email)}</div>
                    </div>
                </div>
            `;
        } 
        else if (selectedTemplate === "bottom-bar") {
            previewHeader.innerHTML = `
                <div class="bottom-bar-header">
                    <div class="modern-left">
                        ${logoHTML}
                        <div class="modern-title">${escapeHTML(biz.name)}</div>
                    </div>
                    <div class="badge"><i data-lucide="shield-check" style="width:12px;height:12px;"></i> Official Document</div>
                </div>
            `;
            
            previewFooter.style.display = "flex";
            previewFooter.innerHTML = `
                <div class="bottom-footer-accent">
                    <span>${escapeHTML(biz.address)}</span>
                    <div class="bottom-footer-contacts">
                        <span>Phone: ${escapeHTML(phoneString)}</span>
                        <span>Email: ${escapeHTML(biz.email)}</span>
                    </div>
                </div>
            `;
        }

        lucide.createIcons();
    }

    // Add new custom business profile
    btnAddBusiness.addEventListener("click", () => {
        const newId = "biz-" + Date.now();
        const newBiz = {
            id: newId,
            name: "New Company LLC",
            phone1: "+1 555-0100",
            phone2: "",
            email: "info@newcompany.com",
            address: "123 Business St, Suite A",
            logoType: "preset",
            logoPreset: "🏢",
            logoCustom: null
        };

        businesses.push(newBiz);
        activeBusinessId = newId;
        
        saveState();
        renderBusinessList();
        selectBusiness(newId);
    });

    // Delete business profile
    function deleteBusiness(id) {
        if (businesses.length <= 1) {
            alert("At least one business profile is required.");
            return;
        }

        const confirmDelete = confirm("Are you sure you want to delete this business profile?");
        if (!confirmDelete) return;

        businesses = businesses.filter(b => b.id !== id);
        
        // If deleted profile was the active one, shift active to first profile
        if (activeBusinessId === id) {
            activeBusinessId = businesses[0].id;
        }

        saveState();
        renderBusinessList();
        selectBusiness(activeBusinessId);
    }

    // Input change listeners (auto-saves and updates preview)
    const inputs = [inputName, inputPhone1, inputPhone2, inputEmail, inputAddress];
    inputs.forEach(input => {
        input.addEventListener("input", () => {
            const biz = businesses.find(b => b.id === activeBusinessId);
            if (biz) {
                // Update properties based on input element ID
                if (input === inputName) biz.name = input.value;
                if (input === inputPhone1) biz.phone1 = input.value;
                if (input === inputPhone2) biz.phone2 = input.value;
                if (input === inputEmail) biz.email = input.value;
                if (input === inputAddress) biz.address = input.value;
                
                saveState();
                updatePreview();
                
                // Update badge and item names live
                selectedProfileBadge.textContent = biz.name.length > 15 ? biz.name.substring(0, 15) + "..." : biz.name;
                const listItem = document.querySelector(`.business-item[data-id="${biz.id}"] .biz-name`);
                if (listItem) listItem.textContent = biz.name;
            }
        });
    });

    // Handle Custom Logo Upload
    inputLogoFile.addEventListener("change", (e) => {
        const file = e.target.files[0];
        if (!file) return;

        // Size check (max 500kb to keep localStorage working without quota crashes)
        if (file.size > 512000) {
            alert("File is too large. Please select a logo under 500 KB.");
            inputLogoFile.value = "";
            return;
        }

        const reader = new FileReader();
        reader.onload = (event) => {
            const base64Data = event.target.result;
            const biz = businesses.find(b => b.id === activeBusinessId);
            if (biz) {
                biz.logoType = "custom";
                biz.logoCustom = base64Data;
                biz.logoPreset = null;
                
                logoPreviewBadge.classList.remove("hidden");
                // Remove active styling from preset buttons
                document.querySelectorAll(".preset-logo-btn").forEach(btn => btn.classList.remove("active"));

                saveState();
                renderBusinessList();
                updatePreview();
            }
        };
        reader.readAsDataURL(file);
    });

    // Remove Custom Logo
    btnRemoveLogo.addEventListener("click", () => {
        const biz = businesses.find(b => b.id === activeBusinessId);
        if (biz) {
            biz.logoType = "preset";
            biz.logoPreset = presetLogos[0].icon;
            biz.logoCustom = null;
            selectedPresetLogoIndex = 0;
            
            logoPreviewBadge.classList.add("hidden");
            inputLogoFile.value = ""; // Clear file input
            
            saveState();
            updatePresetLogoUI();
            renderBusinessList();
            updatePreview();
        }
    });

    // Template option selection
    templateOptions.forEach(opt => {
        opt.addEventListener("click", () => {
            templateOptions.forEach(o => o.classList.remove("active"));
            opt.classList.add("active");
            
            selectedTemplate = opt.dataset.template;
            saveState();
            updatePreview();
        });
    });

    // Utility: Simple HTML escaping
    function escapeHTML(str) {
        if (!str) return "";
        return str
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#039;");
    }

    // ==========================================================================
    // Word Document Generation Module (.docx)
    // ==========================================================================

    btnExport.addEventListener("click", async () => {
        if (!window.docx) {
            alert("Word generator engine failed to load. Please verify your internet connection.");
            return;
        }

        const biz = businesses.find(b => b.id === activeBusinessId);
        if (!biz) return;

        btnExport.classList.add("loading");
        btnExport.innerHTML = `<i data-lucide="loader-2"></i> Compiling Word Document...`;
        lucide.createIcons();

        try {
            const phoneString = biz.phone2 ? `${biz.phone1} | ${biz.phone2}` : biz.phone1;
            let headerElement = [];

            // Helper to load logo as image run if custom
            let logoImageRun = null;
            if (biz.logoType === "custom" && biz.logoCustom) {
                try {
                    const imgBuffer = base64ToUint8Array(biz.logoCustom);
                    logoImageRun = new ImageRun({
                        data: imgBuffer,
                        transformation: {
                            width: 80,
                            height: 40
                        }
                    });
                } catch (e) {
                    console.error("Failed to generate image buffer for Word. Using Text fallback", e);
                }
            }

            // Define header children based on templates
            if (selectedTemplate === "modern") {
                // Table layout for left/right spacing
                const headerTable = new Table({
                    width: { size: 100, type: WidthType.PERCENTAGE },
                    borders: {
                        top: { style: BorderStyle.NONE },
                        bottom: { style: BorderStyle.SINGLE, size: 24, color: "03B082" }, // 3pt teal line
                        left: { style: BorderStyle.NONE },
                        right: { style: BorderStyle.NONE }
                    },
                    rows: [
                        new TableRow({
                            children: [
                                new TableCell({
                                    width: { size: 50, type: WidthType.PERCENTAGE },
                                    borders: {
                                        top: { style: BorderStyle.NONE },
                                        bottom: { style: BorderStyle.NONE },
                                        left: { style: BorderStyle.NONE },
                                        right: { style: BorderStyle.NONE }
                                    },
                                    children: [
                                        new Paragraph({
                                            children: logoImageRun ? [logoImageRun] : [
                                                new TextRun({
                                                    text: biz.logoPreset || "🏢",
                                                    size: 32
                                                })
                                            ],
                                            spacing: { after: 120 }
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({
                                                    text: biz.name,
                                                    bold: true,
                                                    size: 32, // 16pt
                                                    color: "1E293B",
                                                    font: "Poppins"
                                                })
                                            ]
                                        })
                                    ]
                                }),
                                new TableCell({
                                    width: { size: 50, type: WidthType.PERCENTAGE },
                                    borders: {
                                        top: { style: BorderStyle.NONE },
                                        bottom: { style: BorderStyle.NONE },
                                        left: { style: BorderStyle.NONE },
                                        right: { style: BorderStyle.NONE }
                                    },
                                    children: [
                                        new Paragraph({
                                            alignment: AlignmentType.RIGHT,
                                            children: [
                                                new TextRun({
                                                    text: biz.address,
                                                    size: 19, // 9.5pt
                                                    color: "64748B",
                                                    font: "Poppins"
                                                })
                                            ],
                                            spacing: { after: 80 }
                                        }),
                                        new Paragraph({
                                            alignment: AlignmentType.RIGHT,
                                            children: [
                                                new TextRun({
                                                    text: `Phone: ${phoneString}`,
                                                    size: 19,
                                                    color: "64748B",
                                                    font: "Poppins"
                                                })
                                            ],
                                            spacing: { after: 80 }
                                        }),
                                        new Paragraph({
                                            alignment: AlignmentType.RIGHT,
                                            children: [
                                                new TextRun({
                                                    text: `Email: ${biz.email}`,
                                                    size: 19,
                                                    color: "64748B",
                                                    font: "Poppins"
                                                })
                                            ]
                                        })
                                    ]
                                })
                            ]
                        })
                    ]
                });

                headerElement = [headerTable];
            } 
            else if (selectedTemplate === "minimalist") {
                headerElement = [
                    new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: logoImageRun ? [logoImageRun] : [
                            new TextRun({ text: biz.logoPreset || "🏢", size: 36 })
                        ],
                        spacing: { after: 120 }
                    }),
                    new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [
                            new TextRun({
                                text: biz.name.toUpperCase(),
                                bold: true,
                                size: 36, // 18pt
                                color: "1E293B",
                                font: "Poppins"
                            })
                        ],
                        spacing: { after: 120 }
                    }),
                    new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [
                            new TextRun({
                                text: `${biz.address}   |   ${phoneString}   |   ${biz.email}`,
                                size: 18, // 9pt
                                color: "64748B",
                                font: "Poppins"
                            })
                        ],
                        spacing: { after: 160 }
                    }),
                    new Paragraph({
                        borders: {
                            bottom: { style: BorderStyle.SINGLE, size: 8, color: "E2E8F0" }
                        }
                    })
                ];
            } 
            else if (selectedTemplate === "split") {
                const headerTable = new Table({
                    width: { size: 100, type: WidthType.PERCENTAGE },
                    borders: {
                        top: { style: BorderStyle.NONE },
                        bottom: { style: BorderStyle.SINGLE, size: 8, color: "E2E8F0" },
                        left: { style: BorderStyle.NONE },
                        right: { style: BorderStyle.NONE }
                    },
                    rows: [
                        new TableRow({
                            children: [
                                new TableCell({
                                    width: { size: 50, type: WidthType.PERCENTAGE },
                                    borders: {
                                        top: { style: BorderStyle.NONE },
                                        bottom: { style: BorderStyle.NONE },
                                        left: { style: BorderStyle.NONE },
                                        right: { style: BorderStyle.NONE }
                                    },
                                    children: [
                                        new Paragraph({
                                            children: logoImageRun ? [logoImageRun] : [
                                                new TextRun({ text: biz.logoPreset || "🏢", size: 32 })
                                            ],
                                            spacing: { after: 120 }
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({
                                                    text: biz.name,
                                                    bold: true,
                                                    size: 36,
                                                    color: "03B082",
                                                    font: "Poppins"
                                                })
                                            ]
                                        })
                                    ]
                                }),
                                new TableCell({
                                    width: { size: 50, type: WidthType.PERCENTAGE },
                                    borders: {
                                        top: { style: BorderStyle.NONE },
                                        bottom: { style: BorderStyle.NONE },
                                        left: { style: BorderStyle.SINGLE, size: 24, color: "FFC339" }, // Gold border separating details
                                        right: { style: BorderStyle.NONE }
                                    },
                                    children: [
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "CONTACT DETAILS", bold: true, size: 18, color: "1E293B", font: "Poppins" })
                                            ],
                                            spacing: { after: 100 }
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: `Address: ${biz.address}`, size: 18, color: "64748B", font: "Poppins" })
                                            ],
                                            spacing: { after: 60 }
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: `Phone: ${phoneString}`, size: 18, color: "64748B", font: "Poppins" })
                                            ],
                                            spacing: { after: 60 }
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: `Email: ${biz.email}`, size: 18, color: "64748B", font: "Poppins" })
                                            ]
                                        })
                                    ]
                                })
                            ]
                        })
                    ]
                });

                headerElement = [headerTable];
            } 
            else if (selectedTemplate === "bottom-bar") {
                // Top header is just Name & Logo
                const topTable = new Table({
                    width: { size: 100, type: WidthType.PERCENTAGE },
                    borders: {
                        top: { style: BorderStyle.NONE },
                        bottom: { style: BorderStyle.NONE },
                        left: { style: BorderStyle.NONE },
                        right: { style: BorderStyle.NONE }
                    },
                    rows: [
                        new TableRow({
                            children: [
                                new TableCell({
                                    width: { size: 70, type: WidthType.PERCENTAGE },
                                    borders: {
                                        top: { style: BorderStyle.NONE },
                                        bottom: { style: BorderStyle.NONE },
                                        left: { style: BorderStyle.NONE },
                                        right: { style: BorderStyle.NONE }
                                    },
                                    children: [
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: biz.name, bold: true, size: 36, color: "1E293B", font: "Poppins" })
                                            ]
                                        })
                                    ]
                                }),
                                new TableCell({
                                    width: { size: 30, type: WidthType.PERCENTAGE },
                                    borders: {
                                        top: { style: BorderStyle.NONE },
                                        bottom: { style: BorderStyle.NONE },
                                        left: { style: BorderStyle.NONE },
                                        right: { style: BorderStyle.NONE }
                                    },
                                    children: [
                                        new Paragraph({
                                            alignment: AlignmentType.RIGHT,
                                            children: logoImageRun ? [logoImageRun] : [
                                                new TextRun({ text: biz.logoPreset || "🏢", size: 32 })
                                            ]
                                        })
                                    ]
                                })
                            ]
                        })
                    ]
                });

                headerElement = [topTable];
            }

            // Define body template sections
            const documentBody = [
                new Paragraph({
                    children: [
                        new TextRun({
                            text: "SUBJECT: CONFIRMATION OF LETTERHEAD DETAILS",
                            bold: true,
                            size: 24, // 12pt
                            color: "1E293B",
                            font: "Poppins"
                        })
                    ],
                    spacing: { before: 480, after: 240 } // 24pt before, 12pt after
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "Dear [Recipient],", font: "Poppins" })
                    ],
                    spacing: { after: 240 }
                }),
                new Paragraph({
                    children: [
                        new TextRun({
                            text: "This document is a professionally styled letterhead template generated dynamically via the Ocampa letterhead processing app. The business details are auto-inserted into the margins and structural columns, allowing you to focus entirely on compiling the core body content without re-typing header and footer parameters.",
                            font: "Poppins"
                        })
                    ],
                    spacing: { after: 240 }
                }),
                new Paragraph({
                    children: [
                        new TextRun({
                            text: "This layout has been successfully optimized for Microsoft Word processing. Please erase this dummy message to continue typing your official communication details.",
                            font: "Poppins"
                        })
                    ],
                    spacing: { after: 480 }
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "Best Regards,", font: "Poppins" })
                    ],
                    spacing: { after: 720 }
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "___________________________", color: "CBD5E1", font: "Poppins" })
                    ],
                    spacing: { after: 120 }
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "Administrative Specialist", bold: true, font: "Poppins" })
                    ],
                    spacing: { after: 60 }
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: biz.name, font: "Poppins" })
                    ]
                })
            ];

            // Define footer sections if "bottom-bar" is selected
            let documentFooter = null;
            if (selectedTemplate === "bottom-bar") {
                const footerTable = new Table({
                    width: { size: 100, type: WidthType.PERCENTAGE },
                    borders: {
                        top: { style: BorderStyle.SINGLE, size: 24, color: "FFC339" }, // Gold top border line
                        bottom: { style: BorderStyle.NONE },
                        left: { style: BorderStyle.NONE },
                        right: { style: BorderStyle.NONE }
                    },
                    rows: [
                        new TableRow({
                            children: [
                                new TableCell({
                                    width: { size: 60, type: WidthType.PERCENTAGE },
                                    borders: {
                                        top: { style: BorderStyle.NONE },
                                        bottom: { style: BorderStyle.NONE },
                                        left: { style: BorderStyle.NONE },
                                        right: { style: BorderStyle.NONE }
                                    },
                                    children: [
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: biz.address, size: 16, color: "64748B", font: "Poppins" })
                                            ]
                                        })
                                    ]
                                }),
                                new TableCell({
                                    width: { size: 40, type: WidthType.PERCENTAGE },
                                    borders: {
                                        top: { style: BorderStyle.NONE },
                                        bottom: { style: BorderStyle.NONE },
                                        left: { style: BorderStyle.NONE },
                                        right: { style: BorderStyle.NONE }
                                    },
                                    children: [
                                        new Paragraph({
                                            alignment: AlignmentType.RIGHT,
                                            children: [
                                                new TextRun({ text: `Phone: ${phoneString}\nEmail: ${biz.email}`, size: 16, color: "64748B", font: "Poppins" })
                                            ]
                                        })
                                    ]
                                })
                            ]
                        })
                    ]
                });
                
                documentFooter = new Footer({
                    children: [footerTable]
                });
            }

            // Create Word Doc Object
            const doc = new Document({
                sections: [{
                    properties: {
                        topMargin: 1000,
                        bottomMargin: 1000,
                        leftMargin: 1200,
                        rightMargin: 1200
                    },
                    headers: {
                        default: new Header({
                            children: headerElement
                        })
                    },
                    footers: documentFooter ? {
                        default: documentFooter
                    } : undefined,
                    children: documentBody
                }]
            });

            // Write File
            const docxBlob = await Packer.toBlob(doc);
            
            // Trigger browser download
            const url = URL.createObjectURL(docxBlob);
            const a = document.createElement("a");
            a.href = url;
            a.download = `${biz.name.replace(/[^a-z0-9]/gi, '_').toLowerCase()}_letterhead.docx`;
            document.body.appendChild(a);
            a.click();
            
            // Clean up
            setTimeout(() => {
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
            }, 100);

        } catch (err) {
            console.error("Export compilation error:", err);
            alert("Error exporting document: " + err.message);
        } finally {
            // Restore button state
            btnExport.classList.remove("loading");
            btnExport.innerHTML = `<i data-lucide="file-word"></i> Export Letterhead to Microsoft Word`;
            lucide.createIcons();
        }
    });

    // Helper: Convert base64 DataURL from FileReader to standard array buffer
    function base64ToUint8Array(base64String) {
        const base64 = base64String.split(',')[1] || base64String;
        const binaryString = window.atob(base64);
        const len = binaryString.length;
        const bytes = new Uint8Array(len);
        for (let i = 0; i < len; i++) {
            bytes[i] = binaryString.charCodeAt(i);
        }
        return bytes;
    }

    // ==========================================================================
    // Init Flow
    // ==========================================================================

    renderPresetLogos();
    renderBusinessList();
    selectBusiness(activeBusinessId);
    
    // Set template active state from saved state
    templateOptions.forEach(opt => {
        if (opt.dataset.template === selectedTemplate) {
            opt.classList.add("active");
        } else {
            opt.classList.remove("active");
        }
    });
});
