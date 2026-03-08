import { useState, useEffect } from 'react';
import { motion } from 'framer-motion';
import { Send, CheckCircle, FileSpreadsheet, Loader, Settings } from 'lucide-react';
import * as XLSX from 'xlsx';
import emailjs from '@emailjs/browser';
import './SubsidyForm.css';

const SubsidyForm = () => {
    // Initialize saved count from localStorage
    const getSavedData = () => JSON.parse(localStorage.getItem('subsidyHistory') || '[]');
    const [savedCount, setSavedCount] = useState(getSavedData().length);
    const [fileHandle, setFileHandle] = useState(null);

    const [formData, setFormData] = useState({
        serialNo: '',
        district: '',
        taluka: '',
        schemeName: '',
        beneficiaryName: '',
        email: '',
        inwardNo: '',
        inwardDate: '',
        outwardNo: '',
        outwardDate: '',
        paidDetail: '',
        paidAmount: ''
    });

    const [isSubmitting, setIsSubmitting] = useState(false);
    const [isSuccess, setIsSuccess] = useState(false);

    // Email Configuration (EmailJS)
    const [emailServiceId, setEmailServiceId] = useState(localStorage.getItem('email_service_id') || '');
    const [emailTemplateId, setEmailTemplateId] = useState(localStorage.getItem('email_template_id') || '');
    const [emailPublicKey, setEmailPublicKey] = useState(localStorage.getItem('email_public_key') || '');

    const [showSettings, setShowSettings] = useState(false);

    const handleChange = (e) => {
        setFormData({ ...formData, [e.target.name]: e.target.value });
    };

    const handleConnectFile = async () => {
        try {
            if (!('showSaveFilePicker' in window)) {
                alert("Your browser does not support direct file editing. Please use Chrome, Edge, or Opera on Desktop.");
                return;
            }
            const handle = await window.showSaveFilePicker({
                suggestedName: 'Subsidy_Master_Data.xlsx',
                types: [{
                    description: 'Excel File',
                    accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] },
                }],
            });
            setFileHandle(handle);
            alert("File Connected! New entries will be saved directly to this file.");
        } catch (err) {
            console.error(err);
        }
    };

    const handleSubmit = (e) => {
        e.preventDefault();
        setIsSubmitting(true);

        setTimeout(async () => {
            try {
                const updatedData = saveToStorage();
                if (fileHandle) await writeToFile(fileHandle, updatedData);

                // Auto-send in background
                await sendEmail();

                setIsSubmitting(false);
                setIsSuccess(true);

                setTimeout(() => {
                    setIsSuccess(false);
                    setFormData({
                        serialNo: '',
                        district: '',
                        taluka: '',
                        schemeName: '',
                        componentName: '',
                        beneficiaryName: '',
                        email: '',
                        inwardNo: '',
                        inwardDate: '',
                        outwardNo: '',
                        outwardDate: '',
                        paidDetail: '',
                        paidAmount: ''
                    });
                }, 3000);
            } catch (err) {
                console.error("Error submitting", err);
                setIsSubmitting(false);
                alert("Error: " + err.message);
            }
        }, 1000);
    };

    const saveToStorage = () => {
        const newEntry = {
            "Serial No": formData.serialNo,
            "Beneficiary Name": formData.beneficiaryName,
            "District": formData.district,
            "Taluka": formData.taluka,
            "Scheme Name": formData.schemeName,
            "Component Name": formData.componentName,
            "Email": formData.email,
            "Inward No": formData.inwardNo,
            "Inward Date": formData.inwardDate,
            "Outward No": formData.outwardNo,
            "Outward Date": formData.outwardDate,
            "Paid Detail": formData.paidDetail,
            "Paid Amount": formData.paidAmount ? Number(formData.paidAmount).toFixed(2) : '0.00',
            "Date": new Date().toLocaleDateString(),
            "Time": new Date().toLocaleTimeString()
        };

        const existingData = getSavedData();
        const updatedData = [...existingData, newEntry];
        localStorage.setItem('subsidyHistory', JSON.stringify(updatedData));
        setSavedCount(updatedData.length);
        return updatedData;
    };

    const writeToFile = async (handle, data) => {
        try {
            const ws = XLSX.utils.json_to_sheet(data);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "SubsidyData");
            const excelBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });

            // Adding { keepExistingData: false } fixes the "state cached in an interface object" error
            // It ensures we start a clean write without trying to merge with disk cache
            const writable = await handle.createWritable({ keepExistingData: false });
            await writable.write(excelBuffer);
            await writable.close();
        } catch (err) {
            console.error("File Write Error:", err);
            // If the handle is stale (disk error), alert the user
            if (err.message.includes('state') || err.name === 'NotAllowedError') {
                alert("The Excel file was modified externally or became out of sync. Please click the green File button to reconnect.");
                setFileHandle(null);
            }
            throw err;
        }
    };

    const downloadReport = () => {
        const data = getSavedData();
        if (data.length === 0) return alert("No data to export!");
        const ws = XLSX.utils.json_to_sheet(data);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "SubsidyData");
        XLSX.writeFile(wb, `Subsidy_Report_Full.xlsx`);
    };

    const saveSettings = () => {
        localStorage.setItem('email_service_id', emailServiceId);
        localStorage.setItem('email_template_id', emailTemplateId);
        localStorage.setItem('email_public_key', emailPublicKey);
        setShowSettings(false);
        alert("Email Settings Saved!");
    };

    const sendEmail = async () => {
        const formattedAmount = formData.paidAmount ? Number(formData.paidAmount).toFixed(2) : '0.00';
        const subject = `${formData.schemeName} - ${formData.componentName} Details Received`;
        const body = `We have received your Payment of ₹${formattedAmount} for ${formData.schemeName} and ${formData.componentName}. Outward No: ${formData.outwardNo} Date: ${formData.outwardDate}. Reference No: ${formData.serialNo}.`;

        // Fallback to manual if no keys configured
        if (!emailServiceId || !emailTemplateId || !emailPublicKey) {
            window.location.href = `mailto:${formData.email}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;
            return;
        }

        try {
            // Send matching BOTH possible dashboard variable names to avoid 422 errors
            const templateParams = {
                email: formData.email,
                to_email: formData.email,
                subject: subject,
                message: body,
                scheme_name: formData.schemeName,
                component: formData.componentName,
                serial_no: formData.serialNo,
                district: formData.district,
                taluka: formData.taluka,
                beneficiary_name: formData.beneficiaryName,
                inward_no: formData.inwardNo,
                inward_date: formData.inwardDate,
                outward_no: formData.outwardNo,
                outward_date: formData.outwardDate,
                outwardNo: formData.outwardNo,
                outwardDate: formData.outwardDate,
                paid_detail: formData.paidDetail,
                paid_amount: formattedAmount,
                date: new Date().toLocaleDateString(),
                from_name: "Subsidy Management Portal"
            };

            await emailjs.send(
                emailServiceId,
                emailTemplateId,
                templateParams,
                emailPublicKey
            );
            console.log("Email Auto-Sent via EmailJS");
        } catch (error) {
            console.error("EmailJS Error:", error);
            // Fallback if API fails
            const subject = encodeURIComponent("Manual Approval Backup");
            window.location.href = `mailto:${formData.email}?subject=${subject}`;
        }
    };

    return (
        <div className="subsidy-container">
            <div className="bg-shape shape-1"></div>
            <div className="bg-shape shape-2"></div>

            {/* Email Settings Modal */}
            {showSettings && (
                <div className="settings-modal-overlay">
                    <div className="settings-modal">
                        <h3>Auto-Email Settings</h3>
                        <p style={{ fontSize: '11px', color: '#777', marginBottom: '15px' }}>
                            Ensure your EmailJS Template "To Email" is set to: <strong>{"{{email}}"}</strong>
                        </p>

                        <div className="form-group-light">
                            <label>Service ID</label>
                            <input type="text" value={emailServiceId} onChange={(e) => setEmailServiceId(e.target.value)} placeholder="service_xxxx" />
                        </div>
                        <div className="form-group-light">
                            <label>Template ID</label>
                            <input type="text" value={emailTemplateId} onChange={(e) => setEmailTemplateId(e.target.value)} placeholder="template_xxxx" />
                        </div>
                        <div className="form-group-light">
                            <label>Public Key</label>
                            <input type="text" value={emailPublicKey} onChange={(e) => setEmailPublicKey(e.target.value)} placeholder="user_xxxx" />
                        </div>

                        <div className="modal-actions">
                            <button onClick={saveSettings} className="save-btn">Save Settings</button>
                            <button onClick={() => setShowSettings(false)} className="close-btn">Close</button>
                        </div>
                    </div>
                </div>
            )}

            <motion.div
                className="subsidy-card"
                initial={{ opacity: 0, y: 30 }}
                animate={{ opacity: 1, y: 0 }}
                transition={{ duration: 0.6 }}
            >
                <div className="card-header">
                    <button
                        type="button"
                        onClick={handleConnectFile}
                        className={`file-connect-btn ${fileHandle ? 'connected' : ''}`}
                        title={fileHandle ? "File Connected" : "Connect Local Excel File"}
                    >
                        <FileSpreadsheet size={18} />
                    </button>

                    <h1 className="card-title">Subsidy Portal</h1>
                    <p className="card-subtitle">
                        Entries Saved: <strong>{savedCount}</strong>
                    </p>

                    {savedCount > 0 && (
                        <button onClick={downloadReport} className="download-btn-floating" title="Download Excel Report">
                            <FileSpreadsheet size={20} />
                        </button>
                    )}
                </div>

                {isSuccess ? (
                    <motion.div className="success-message" initial={{ scale: 0.9 }} animate={{ scale: 1 }}>
                        <CheckCircle size={80} className="success-icon" />
                        <h3 className="success-title">Saved Successfully!</h3>
                        <p className="success-desc">Data stored locally. Automated email sent.</p>
                    </motion.div>
                ) : (
                    <form onSubmit={handleSubmit} className="form-grid">
                        <div className="form-group">
                            <label>Serial No</label>
                            <input type="number" name="serialNo" value={formData.serialNo} onChange={handleChange} required />
                        </div>

                        <div className="form-row">
                            <div className="form-group">
                                <label>Inward No</label>
                                <input type="text" name="inwardNo" value={formData.inwardNo} onChange={handleChange} />
                            </div>
                            <div className="form-group">
                                <label>Inward Date</label>
                                <input type="date" name="inwardDate" value={formData.inwardDate} onChange={handleChange} />
                            </div>
                        </div>

                        <div className="form-row">
                            <div className="form-group">
                                <label>District</label>
                                <select name="district" value={formData.district} onChange={handleChange} required>
                                    <option value="">Select District</option>
                                    <option value="Surat">Surat</option>
                                    <option value="Navsari">Navsari</option>
                                    <option value="Tapi">Tapi</option>
                                    <option value="Valsad">Valsad</option>
                                    <option value="Dang">Dang</option>
                                </select>
                            </div>
                            <div className="form-group">
                                <label>Taluka</label>
                                <select name="taluka" value={formData.taluka} onChange={handleChange} required>
                                    <option value="">Select Taluka</option>
                                    <option value="Choryasi">Choryasi</option>
                                    <option value="Kamrej">Kamrej</option>
                                    <option value="Olpad">Olpad</option>
                                    <option value="Mangrol">Mangrol</option>
                                    <option value="Bardoli">Bardoli</option>
                                    <option value="Mandvi">Mandvi</option>
                                    <option value="Umarpada">Umarpada</option>
                                    <option value="Mahuva">Mahuva</option>
                                    <option value="Palsana">Palsana</option>
                                    <option value="Surat City">Surat City</option>
                                    <option value="Navsari">Navsari</option>
                                    <option value="Navsari City">Navsari City</option>
                                    <option value="Jalalpore">Jalalpore</option>
                                    <option value="Chikhali">Chikhali</option>
                                    <option value="Vansda">Vansda</option>
                                    <option value="Gandevi">Gandevi</option>
                                    <option value="Khergam">Khergam</option>
                                    <option value="Valsad">Valsad</option>
                                    <option value="Valsad City">Valsad City</option>
                                    <option value="Dharmpur">Dharmpur</option>
                                    <option value="Pardi">Pardi</option>
                                    <option value="Kaprada">Kaprada</option>
                                    <option value="Umargam">Umargam</option>
                                    <option value="Vapi">Vapi</option>
                                    <option value="Vyara City">Vyara City</option>
                                    <option value="Vyara">Vyara</option>
                                    <option value="Nizar">Nizar</option>
                                    <option value="Uchchhal">Uchchhal</option>
                                    <option value="Songadh">Songadh</option>
                                    <option value="Valod">Valod</option>
                                    <option value="Kukarmunda">Kukarmunda</option>
                                    <option value="Dolvan">Dolvan</option>
                                    <option value="Ahwa">Ahwa</option>
                                    <option value="Subir">Subir</option>
                                    <option value="Waghai">Waghai</option>
                                    <option value="Katargam">Katargam</option>
                                    <option value="Abrama">Abrama</option>
                                    <option value="Adajan">Adajan</option>
                                </select>
                            </div>
                        </div>

                        <div className="form-group">
                            <label>Scheme Name</label>
                            <select name="schemeName" value={formData.schemeName} onChange={handleChange} required>
                                <option value="">Select Scheme</option>
                                <option value="NMEO Oilseed -Normal">NMEO Oilseed -Normal</option>
                                <option value="NMEO Oilseed -SC">NMEO Oilseed -SC</option>
                                <option value="NMEO Oilseed -ST">NMEO Oilseed -ST</option>
                                <option value="NFSM Pulse -Normal">NFSM Pulse -Normal</option>
                                <option value="NFSM Pulse -SC">NFSM Pulse -SC</option>
                                <option value="NFSM Pulse -ST">NFSM Pulse -ST</option>
                                <option value="NFSM Nutri cereal -Normal">NFSM Nutri cereal -Normal</option>
                                <option value="NFSM Nutri cereal -SC">NFSM Nutri cereal -SC</option>
                                <option value="NFSM Nutri cereal -ST">NFSM Nutri cereal -ST</option>
                                <option value="NFSM Commercial Crop S'cane -Normal">NFSM Commercial Crop S'cane -Normal</option>
                                <option value="NFSM Commercial Crop S'cane -SC">NFSM Commercial Crop S'cane -SC</option>
                                <option value="NFSM Commercial Crop S'cane -ST">NFSM Commercial Crop S'cane -ST</option>
                                <option value="NFSM TRFA -Normal">NFSM TRFA -Normal</option>
                                <option value="NFSM TRFA -SC">NFSM TRFA -SC</option>
                                <option value="NFSM TRFA -ST">NFSM TRFA -ST</option>
                                <option value="NMSA RAD -Normal">NMSA RAD -Normal</option>
                                <option value="NMSA RAD -SC">NMSA RAD -SC</option>
                                <option value="NMSA RAD -ST">NMSA RAD -ST</option>
                                <option value="Seed Village SMSP -Normal">Seed Village SMSP -Normal</option>
                                <option value="Seed Village SMSP -SC">Seed Village SMSP -SC</option>
                                <option value="Seed Village SMSP -ST">Seed Village SMSP -ST</option>
                                <option value="SMAM-Normal">SMAM-Normal</option>
                                <option value="SMAM-SC">SMAM-SC</option>
                                <option value="SMAM-ST">SMAM-ST</option>
                                <option value="AGR-50">AGR-50</option>
                                <option value="RKVY -Project">RKVY -Project</option>
                                <option value="RKVY SH & F SHC-General">RKVY SH & F SHC-General</option>
                                <option value="RKVY SH & F SHC-SC">RKVY SH & F SHC-SC</option>
                                <option value="RKVY SH & F SHC-ST">RKVY SH & F SHC-ST</option>
                                <option value="PMRKVY PKVY-General">PMRKVY PKVY-General</option>
                                <option value="PMRKVY PKVY-SC">PMRKVY PKVY-SC</option>
                                <option value="PMRKVY PKVY-ST">PMRKVY PKVY-ST</option>
                                <option value="Digital crop Survey-Kharif PFMS">Digital crop Survey-Kharif PFMS</option>
                                <option value="NMSA -SHC">NMSA -SHC</option>
                                <option value="Digital crop Survey-Kharif SNA SPARSH">Digital crop Survey-Kharif SNA SPARSH</option>
                                <option value="Digital crop Survey-Rabi SNA SPARSH">Digital crop Survey-Rabi SNA SPARSH</option>
                                <option value="Agristack Farmer Registry">Agristack Farmer Registry</option>
                                <option value="NFSM Wheat -Normal">NFSM Wheat -Normal</option>
                                <option value="NFSM Wheat -SC">NFSM Wheat -SC</option>
                                <option value="NFSM Wheat -ST">NFSM Wheat -ST</option>
                                <option value="Mission for Atmanirbharata in Pulse -Normal">Mission for Atmanirbharata in Pulse -Normal</option>
                                <option value="Mission for Atmanirbharata in Pulse -SC">Mission for Atmanirbharata in Pulse -SC</option>
                                <option value="Mission for Atmanirbharata in Pulse -ST">Mission for Atmanirbharata in Pulse -ST</option>
                            </select>
                        </div>

                        <div className="form-group">
                            <label>Component Name</label>
                            <select name="componentName" value={formData.componentName} onChange={handleChange} required>
                                <option value="">Select Component</option>
                                <option value="Distribution of Certi.-Seed Groundnut">Distribution of Certi.-Seed Groundnut</option>
                                <option value="Distribution of Certi.-Seed Castor">Distribution of Certi.-Seed Castor</option>
                                <option value="Distribution of Certi.-Seed Sesamum">Distribution of Certi.-Seed Sesamum</option>
                                <option value="Distribution of Certi.-Seed Soyabean">Distribution of Certi.-Seed Soyabean</option>
                                <option value="Block Demonstration - Kharif G'nut">Block Demonstration - Kharif G'nut</option>
                                <option value="Block Demonstration - Castor">Block Demonstration - Castor</option>
                                <option value="Block Demonstration - Kharif Sesamum">Block Demonstration - Kharif Sesamum</option>
                                <option value="Block Demonstration - Soyabean">Block Demonstration - Soyabean</option>
                                <option value="Block Demonstration - Summer G'nut">Block Demonstration - Summer G'nut</option>
                                <option value="Block Demonstration - Summer Sesamum">Block Demonstration - Summer Sesamum</option>
                                <option value="IPM/FFS">IPM/FFS</option>
                                <option value="Gypsum">Gypsum</option>
                                <option value="Rhizobium/PSB/ZSB/Azatobacter/ Micorhizha">Rhizobium/PSB/ZSB/Azatobacter/ Micorhizha</option>
                                <option value="P P Equipment Sprayer (> 16 Ltr Cap)">P P Equipment Sprayer (&gt; 16 Ltr Cap)</option>
                                <option value="Cluster Demonstration-Arhar">Cluster Demonstration-Arhar</option>
                                <option value="Cluster Demonstration-Gram">Cluster Demonstration-Gram</option>
                                <option value="Cluster Demonstration-Urad">Cluster Demonstration-Urad</option>
                                <option value="Cluster Demonstration-Moong">Cluster Demonstration-Moong</option>
                                <option value="Cropping System Based Demonstration -Tur-S Moong">Cropping System Based Demonstration -Tur-S Moong</option>
                                <option value="Cropping System Based Demonstration -Moong/Urd-WB">Cropping System Based Demonstration -Moong/Urd-WB</option>
                                <option value="Cropping System Based Demonstration -Tur-Gram">Cropping System Based Demonstration -Tur-Gram</option>
                                <option value="Distribution of Certi.-Seed (<10 Yrs)-Arhar">Distribution of Certi.-Seed (&lt;10 Yrs)-Arhar</option>
                                <option value="Distribution of Certi.-Seed (<10 Yrs)-Gram">Distribution of Certi.-Seed (&lt;10 Yrs)-Gram</option>
                                <option value="Distribution of Certi.-Seed (<10 Yrs)-Urad">Distribution of Certi.-Seed (&lt;10 Yrs)-Urad</option>
                                <option value="Distribution of Certi.-Seed (<10 Yrs)-Moong">Distribution of Certi.-Seed (&lt;10 Yrs)-Moong</option>
                                <option value="Micro Nutrients">Micro Nutrients</option>
                                <option value="Gypsum/Bentonite Sulphur">Gypsum/Bentonite Sulphur</option>
                                <option value="Plant Protection Chemicals & Bio-agents">Plant Protection Chemicals &amp; Bio-agents</option>
                                <option value="Weedicides">Weedicides</option>
                                <option value="Cropping System Based Training">Cropping System Based Training</option>
                                <option value="PMT (District Level Expense)">PMT (District Level Expense)</option>
                                <option value="Cluster Frontline Demonstration-Jowar">Cluster Frontline Demonstration-Jowar</option>
                                <option value="Cluster Frontline Demonstration-Ragi">Cluster Frontline Demonstration-Ragi</option>
                                <option value="Distribution of Seed (Hybrid Nutritive) variety-Jowar">Distribution of Seed (Hybrid Nutritive) variety-Jowar</option>
                                <option value="Distribution of Certi.-Seed HYV (<10 Yrs)-Jowar">Distribution of Certi.-Seed HYV (&lt;10 Yrs)-Jowar</option>
                                <option value="Distribution of Certi.-Seed HYV (<10 Yrs)-Ragi">Distribution of Certi.-Seed HYV (&lt;10 Yrs)-Ragi</option>
                                <option value="Post Harvest Unit">Post Harvest Unit</option>
                                <option value="District Level Festival">District Level Festival</option>
                                <option value="Demostration (Intercrop or Single eye bud technology)">Demostration (Intercrop or Single eye bud technology)</option>
                                <option value="Tissue culture Plant / Seedling Production/ Distribution">Tissue culture Plant / Seedling Production/ Distribution</option>
                                <option value="Demonstration Improved Technology -Gram">Demonstration Improved Technology -Gram</option>
                                <option value="Cropping System (Rice/Wheat) based">Cropping System (Rice/Wheat) based</option>
                                <option value="Cropping System (Coarse Cereal) based">Cropping System (Coarse Cereal) based</option>
                                <option value="Cropping System (Oilseed) based">Cropping System (Oilseed) based</option>
                                <option value="Cropping System (Fibre) based">Cropping System (Fibre) based</option>
                                <option value="Cropping System (Pulse) based">Cropping System (Pulse) based</option>
                                <option value="Certifide Seed Distribution -Wheat">Certifide Seed Distribution -Wheat</option>
                                <option value="Certifide Seed Distribution- Paddy">Certifide Seed Distribution- Paddy</option>
                                <option value="Certifide Seed Distribution- Summer Groundnut">Certifide Seed Distribution- Summer Groundnut</option>
                                <option value="Farm Machinery Bank ( 10.00 Lakh)">Farm Machinery Bank ( 10.00 Lakh)</option>
                                <option value="Farm Machinery Bank ( 25.00 Lakh)">Farm Machinery Bank ( 25.00 Lakh)</option>
                                <option value="Farm Machinery Bank ( 100.00 Lakh)">Farm Machinery Bank ( 100.00 Lakh)</option>
                                <option value="Post Harvest Implements">Post Harvest Implements</option>
                                <option value="Tractor">Tractor</option>
                                <option value="Farmer Training">Farmer Training</option>
                                <option value="Personal">Personal</option>
                                <option value="PMT-Contigency (District Level Expense)">PMT-Contigency (District Level Expense)</option>
                                <option value="Soil Health Card Printing">Soil Health Card Printing</option>
                                <option value="Sample Collection Charge">Sample Collection Charge</option>
                                <option value="Cluster Formation & Capacity Building">Cluster Formation &amp; Capacity Building</option>
                                <option value="Remunration to Surveyar">Remunration to Surveyar</option>
                                <option value="Power tiller">Power tiller</option>
                                <option value="Combined Harvester">Combined Harvester</option>
                                <option value="Laser Land Laveller">Laser Land Laveller</option>
                                <option value="Reaper cum Binder">Reaper cum Binder</option>
                                <option value="Mobile Shredder">Mobile Shredder</option>
                                <option value="Belar">Belar</option>
                                <option value="Contractual Man Power Service">Contractual Man Power Service</option>
                                <option value="Chemicals">Chemicals</option>
                                <option value="P P Equipment Sprayer (12- 16 Ltr Cap)">P P Equipment Sprayer (12- 16 Ltr Cap)</option>
                                <option value="VSTL soil Sample Analysis, printing & Misc">VSTL soil Sample Analysis, printing &amp; Misc</option>
                                <option value="Other Implements">Other Implements</option>
                                <option value="Farmer Awareness-Rs. 10(2023-24)">Farmer Awareness-Rs. 10(2023-24)</option>
                                <option value="Officer Training">Officer Training</option>
                                <option value="Deployment Of Man power">Deployment Of Man power</option>
                                <option value="Certifide Seed Distribution -Green Gram">Certifide Seed Distribution -Green Gram</option>
                                <option value="Service Charge To Regional Council">Service Charge To Regional Council</option>
                                <option value="Farmer Awareness-Rs. 5(2024-25)">Farmer Awareness-Rs. 5(2024-25)</option>
                                <option value="Remunration to VC">Remunration to VC</option>
                                <option value="Plough">Plough</option>
                                <option value="Rotavator">Rotavator</option>
                                <option value="Incentives To Farmers">Incentives To Farmers</option>
                                <option value="Cluster Demonstration-Wheat">Cluster Demonstration-Wheat</option>
                                <option value="Cropping System Based Demo Wheat">Cropping System Based Demo Wheat</option>
                                <option value="Nutrient Management">Nutrient Management</option>
                                <option value="Plant Protection Measures">Plant Protection Measures</option>
                                <option value="Certifide Seed Distribution -Pegion pea">Certifide Seed Distribution -Pegion pea</option>
                                <option value="Distribution of Certi.-Seed (<5 Yrs)- Green Gram">Distribution of Certi.-Seed (&lt;5 Yrs)- Green Gram</option>
                                <option value="Distribution of Certi.-Seed (>5 Yrs)- Green Gram">Distribution of Certi.-Seed (&gt;5 Yrs)- Green Gram</option>
                            </select>
                        </div>

                        <div className="form-row">
                            <div className="form-group">
                                <label>Outward No</label>
                                <input type="text" name="outwardNo" value={formData.outwardNo} onChange={handleChange} />
                            </div>
                            <div className="form-group">
                                <label>Outward Date</label>
                                <input type="date" name="outwardDate" value={formData.outwardDate} onChange={handleChange} />
                            </div>
                        </div>

                        <div className="form-row">
                            <div className="form-group">
                                <label>Payee Detail</label>
                                <select name="paidDetail" value={formData.paidDetail} onChange={handleChange}>
                                    <option value="">Select Payee</option>
                                    <option value="Agri Business Centre - Olpad">Agri Business Centre - Olpad</option>
                                    <option value="GATL KSK-Anaval">GATL KSK-Anaval</option>
                                    <option value="GATL KSK-Mandvi">GATL KSK-Mandvi</option>
                                    <option value="GATL KSK-Mosali">GATL KSK-Mosali</option>
                                    <option value="GATL KSK-Songadh">GATL KSK-Songadh</option>
                                    <option value="GATL KSK-ZANKHVAV">GATL KSK-ZANKHVAV</option>
                                    <option value="Agri Business Centre - Kapadbandh">Agri Business Centre - Kapadbandh</option>
                                    <option value="GSFC Agrotech Limited Vadodara">GSFC Agrotech Limited Vadodara</option>
                                    <option value="Agri Business Centre - Kadod">Agri Business Centre - Kadod</option>
                                    <option value="Personal">Personal</option>
                                    <option value="GATL KSK-Kukarmunda">GATL KSK-Kukarmunda</option>
                                    <option value="Katasvan vibhag Fal Shakahhari utpadakoni sahakari mandali Uchchhal">Katasvan vibhag Fal Shakahhari utpadakoni sahakari mandali Uchchhal</option>
                                    <option value="GATL KSK-Umarpada">GATL KSK-Umarpada</option>
                                    <option value="ARC Dolvan">ARC Dolvan</option>
                                    <option value="ARC Vyara">ARC Vyara</option>
                                    <option value="GATL KSK-Vyara">GATL KSK-Vyara</option>
                                    <option value="GATL KSK-Dolvan">GATL KSK-Dolvan</option>
                                    <option value="GATL KSK-Nizar">GATL KSK-Nizar</option>
                                    <option value="Shree Ganesh Machinery-Songadh">Shree Ganesh Machinery-Songadh</option>
                                    <option value="Shiv Shakti Agro Centre-Zari">Shiv Shakti Agro Centre-Zari</option>
                                    <option value="Auto care-Vyara">Auto care-Vyara</option>
                                    <option value="GATL KSK-Ahwa">GATL KSK-Ahwa</option>
                                    <option value="GATL KSK-Uchchhal">GATL KSK-Uchchhal</option>
                                    <option value="Shree Laxmi narayan Agency, Kadodara">Shree Laxmi narayan Agency, Kadodara</option>
                                    <option value="ARC Tankal">ARC Tankal</option>
                                    <option value="ARC Pankhadi">ARC Pankhadi</option>
                                    <option value="GATL KSK-Vansda">GATL KSK-Vansda</option>
                                    <option value="GATL KSK-Chikhli">GATL KSK-Chikhli</option>
                                    <option value="ARC Chikhli">ARC Chikhli</option>
                                    <option value="ARC Kandolpada">ARC Kandolpada</option>
                                    <option value="GATL KSK-Vesma">GATL KSK-Vesma</option>
                                    <option value="GATL KSK-Khergam">GATL KSK-Khergam</option>
                                    <option value="GATL KSK-Pardi">GATL KSK-Pardi</option>
                                    <option value="Shree Krupa Agro Center, Maroli">Shree Krupa Agro Center, Maroli</option>
                                    <option value="GATL KSK-Dharampur">GATL KSK-Dharampur</option>
                                    <option value="ARC Umarpada">ARC Umarpada</option>
                                    <option value="ARC Rumkitlav">ARC Rumkitlav</option>
                                    <option value="Diya traders Olpad">Diya traders Olpad</option>
                                    <option value="Khedut Agro Golaod Chikhli">Khedut Agro Golaod Chikhli</option>
                                    <option value="The Vankal Mota kheduts m f d">The Vankal Mota kheduts m f d</option>
                                    <option value="GATL KSK-Valod">GATL KSK-Valod</option>
                                    <option value="Shree Kailash Machinery Buhari">Shree Kailash Machinery Buhari</option>
                                    <option value="ARC Ankleshwar">ARC Ankleshwar</option>
                                    <option value="Tapi Machinery Nizar">Tapi Machinery Nizar</option>
                                    <option value="Kansheliya Mandi">Kansheliya Mandi</option>
                                    <option value="Vidhi corporation Vyara">Vidhi corporation Vyara</option>
                                    <option value="GATL KSK-Madhi">GATL KSK-Madhi</option>
                                    <option value="GATL KSK-Olpad">GATL KSK-Olpad</option>
                                    <option value="ARC charvat">ARC charvat</option>
                                    <option value="Mahadev Enterprise">Mahadev Enterprise</option>
                                    <option value="Mahakal Engineering">Mahakal Engineering</option>
                                    <option value="GATL KSK-Mahuva">GATL KSK-Mahuva</option>
                                    <option value="ARC Bansud">ARC Bansud</option>
                                    <option value="Mahuva pradesh sahakari">Mahuva pradesh sahakari</option>
                                    <option value="Enviro laboratories Pvt. Ltd., Rajkot">Enviro laboratories Pvt. Ltd., Rajkot</option>
                                    <option value="Dang Natural Farmers Producers Co. Ltd.">Dang Natural Farmers Producers Co. Ltd.</option>
                                    <option value="Shree sardar patel institute of development">Shree sardar patel institute of development</option>
                                    <option value="Khapri nadi taluka k & V M waghai">Khapri nadi taluka k &amp; V M waghai</option>
                                    <option value="Mandvi taluka kheti pak anaj & vech kendra">Mandvi taluka kheti pak anaj &amp; vech kendra</option>
                                    <option value="Gigasmaru">Gigasmaru</option>
                                    <option value="Khedut sa. kh. U mara li Mandali">Khedut sa. kh. U mara li Mandali</option>
                                    <option value="Shree daxihan Vibhag kh. s. v. Mandali">Shree daxihan Vibhag kh. s. v. Mandali</option>
                                    <option value="Indus T V U S M manapada">Indus T V U S M manapada</option>
                                    <option value="ARC Madhi">ARC Madhi</option>
                                    <option value="Techno Enterprise Ankleshwar">Techno Enterprise Ankleshwar</option>
                                    <option value="Bij nigam Vyara">Bij nigam Vyara</option>
                                    <option value="GUJCOMASOL - Amaragadh pad">GUJCOMASOL - Amaragadh pad</option>
                                    <option value="ARC Ahwa">ARC Ahwa</option>
                                    <option value="Khedut Agro Golaod Chikhali">Khedut Agro Golaod Chikhali</option>
                                    <option value="ARC Khergam">ARC Khergam</option>
                                    <option value="ARC Songadh">ARC Songadh</option>
                                    <option value="V O P-dedhuan khedut Anarak samiti">V O P-dedhuan khedut Anarak samiti</option>
                                    <option value="J K Enterprise, Mahesana">J K Enterprise, Mahesana</option>
                                    <option value="Real Scientific Ankleshwar">Real Scientific Ankleshwar</option>
                                    <option value="Marut Enterprise-Ahmedabad">Marut Enterprise-Ahmedabad</option>
                                    <option value="Suraj tech-Chem Pvt. Ltd.">Suraj tech-Chem Pvt. Ltd.</option>
                                    <option value="Bharat Marketing Aurangabad">Bharat Marketing Aurangabad</option>
                                    <option value="A l l Enterprise-Valsad">A l l Enterprise-Valsad</option>
                                    <option value="Karni Constructions & Supplies, Amreli">Karni Constructions &amp; Supplies, Amreli</option>
                                    <option value="B I T Enterprise, Junagadh">B I T Enterprise, Junagadh</option>
                                    <option value="United Enterprise Chandigarh">United Enterprise Chandigarh</option>
                                    <option value="Shrimad Scientific co. junagadh">Shrimad Scientific co. junagadh</option>
                                    <option value="Rishabh Distributers, Junagadh">Rishabh Distributers, Junagadh</option>
                                    <option value="Gajanan Traders Mahesana">Gajanan Traders Mahesana</option>
                                    <option value="M K brothers Enterprise, Kachchh">M K brothers Enterprise, Kachchh</option>
                                    <option value="Satya Enterprise, Patan">Satya Enterprise, Patan</option>
                                    <option value="Dev Enterprise, Mahesana">Dev Enterprise, Mahesana</option>
                                    <option value="Sankalp Enterprise, Mahesana">Sankalp Enterprise, Mahesana</option>
                                    <option value="Keshav Enterprise, Mahesana">Keshav Enterprise, Mahesana</option>
                                    <option value="VST L Asten">VST L Asten</option>
                                    <option value="VST L Isroli">VST L Isroli</option>
                                    <option value="VST L Shivajimal">VST L Shivajimal</option>
                                    <option value="Sun Square Facility Amadavad">Sun Square Facility Amadavad</option>
                                    <option value="Nidhi Chemical Amadavad">Nidhi Chemical Amadavad</option>
                                    <option value="The Nizar Kheti Sah Kha Ve Sangh Ltd.">The Nizar Kheti Sah Kha Ve Sangh Ltd.</option>
                                    <option value="GATL Baroda">GATL Baroda</option>
                                    <option value="Kevya job work Gandhinagar">Kevya job work Gandhinagar</option>
                                    <option value="ARC Vaheval">ARC Vaheval</option>
                                    <option value="Sant Banedas Seva Sangh, Umarpada">Sant Banedas Seva Sangh, Umarpada</option>
                                    <option value="Rameshwar International Surat">Rameshwar International Surat</option>
                                    <option value="Mitul Suppliers Navsari">Mitul Suppliers Navsari</option>
                                    <option value="Shivansh Enterprise, Navsari">Shivansh Enterprise, Navsari</option>
                                    <option value="Dang Waghai F F F O C O S L Bongertha">Dang Waghai F F F O C O S L Bongertha</option>
                                    <option value="ABC Bardoli">ABC Bardoli</option>
                                    <option value="The Singpur M K S M L">The Singpur M K S M L</option>
                                    <option value="Reliable organic certification organization, Bangalore">Reliable organic certification organization, Bangalore</option>
                                    <option value="New Amar Stationery, Surat">New Amar Stationery, Surat</option>
                                    <option value="ARC Surkhai">ARC Surkhai</option>
                                    <option value="Institute for Integrated Rural Development, Aurangabad">Institute for Integrated Rural Development, Aurangabad</option>
                                    <option value="Bharatiya gramin vikash sansthan, Surat">Bharatiya gramin vikash sansthan, Surat</option>
                                    <option value="GUJCOMASOL-Mandvi TKPVSML, Mandvi">GUJCOMASOL-Mandvi TKPVSML, Mandvi</option>
                                    <option value="Krushi bio Science Pvt. Ltd., Surat">Krushi bio Science Pvt. Ltd., Surat</option>
                                    <option value="GUJCOMASOL - Sai Agro, Bardoli">GUJCOMASOL - Sai Agro, Bardoli</option>
                                    <option value="GSSCL-Shrinath Agro Mandvi">GSSCL-Shrinath Agro Mandvi</option>
                                    <option value="GUJCOMASOL - Hardik Agro Agency, Umarpada">GUJCOMASOL - Hardik Agro Agency, Umarpada</option>
                                    <option value="GSSCL-Agri Business Center, Kadod">GSSCL-Agri Business Center, Kadod</option>
                                    <option value="GUJCOMASOL- Jay Ambe Agro Agency, Kapura">GUJCOMASOL- Jay Ambe Agro Agency, Kapura</option>
                                    <option value="Vandematram Construction">Vandematram Construction</option>
                                    <option value="Shiv Trading, Surat">Shiv Trading, Surat</option>
                                    <option value="GUJCOMASOL- Kiskan Agro center, Dharampur">GUJCOMASOL- Kiskan Agro center, Dharampur</option>
                                    <option value="GUJCOMASOL - Kamdhenu Kishi vigyan kendra, Valod">GUJCOMASOL - Kamdhenu Kishi vigyan kendra, Valod</option>
                                    <option value="GUJCOMASOL- Aadgam V K S S ML, Uchchhal">GUJCOMASOL- Aadgam V K S S ML, Uchchhal</option>
                                    <option value="Institute of Social welfare, Vegi, mandvi">Institute of Social welfare, Vegi, mandvi</option>
                                    <option value="Yogi enterprise, Vyara">Yogi enterprise, Vyara</option>
                                    <option value="Shreeji Agro, Songadh">Shreeji Agro, Songadh</option>
                                </select>
                            </div>
                            <div className="form-group">
                                <label>Payee Amount (₹)</label>
                                <input type="number" name="paidAmount" value={formData.paidAmount} onChange={handleChange} />
                            </div>
                        </div>

                        <div className="form-group">
                            <label>Beneficiary No</label>
                            <input type="text" name="beneficiaryName" value={formData.beneficiaryName} onChange={handleChange} required />
                        </div>

                        <div className="form-group">
                            <label>Recipient Email Address</label>
                            <input type="email" name="email" value={formData.email} onChange={handleChange} required />
                        </div>

                        <button type="submit" className="submit-btn" disabled={isSubmitting}>
                            {isSubmitting ? <><Loader className="animate-spin" size={20} /> Processing...</> : <><Send size={20} /> Save & Send Email</>}
                        </button>

                        <div className="form-footer">
                            <div className="footer-item" onClick={() => setShowSettings(true)}>
                                <Settings size={14} />
                                <span>Settings</span>
                            </div>
                            <div className="footer-item" onClick={() => {
                                if (confirm('Clear history?')) {
                                    localStorage.removeItem('subsidyHistory');
                                    setSavedCount(0);
                                }
                            }}>
                                <span>History ({savedCount})</span>
                            </div>
                        </div>
                    </form>
                )}
            </motion.div>
        </div>
    );
};

export default SubsidyForm;
