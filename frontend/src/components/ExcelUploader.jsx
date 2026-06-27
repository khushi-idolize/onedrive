import React, { useState } from 'react';
import axios from 'axios';

export default function ExcelUploader() {
  const [file, setFile] = useState(null);
  const [sheetName, setSheetName] = useState('Sheet1');
  const [status, setStatus] = useState({ type: '', message: '' });
  const [loading, setLoading] = useState(false);

  const handleFileChange = (e) => {
    setFile(e.target.files[0]);
  };

  const handleSubmit = async (e) => {
    e.preventDefault();
    if (!file) {
      setStatus({ type: 'error', message: 'Please select a local Excel file first.' });
      return;
    }

    setLoading(true);
    setStatus({ type: '', message: '' });

    const formData = new FormData();
    formData.append('excelFile', file);
    formData.append('sheetName', sheetName);

    try {
      const response = await axios.post('http://localhost:5000/api/upload-to-onedrive', formData, {
        headers: { 'Content-Type': 'multipart/form-data' },
      });
      setStatus({ type: 'success', message: response.data.message });
      setFile(null);
    } catch (error) {
      setStatus({
        type: 'error',
        message: error.response?.data?.error || 'Something went wrong updating OneDrive.',
      });
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen flex items-center justify-center bg-gray-50 p-6">
      <div className="w-full max-w-md bg-white rounded-xl shadow-md p-8 border border-gray-100">
        <h2 className="text-2xl font-bold text-gray-800 mb-2">Sync Local Sheet to OneDrive</h2>
        <p className="text-sm text-gray-500 mb-6">Update multi-sheet OneDrive files instantly over the cloud.</p>

        <form onSubmit={handleSubmit} className="space-y-5">
          {/* Target Sheet Input */}
          <div>
            <label className="block text-sm font-medium text-gray-700 mb-1">Target Worksheet Name</label>
            <input
              type="text"
              value={sheetName}
              onChange={(e) => setSheetName(e.target.value)}
              className="w-full px-3 py-2 border border-gray-300 rounded-lg shadow-sm focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-transparent text-sm"
              placeholder="e.g., Sheet1, QuarterlyData"
            />
          </div>

          {/* File Input */}
          <div>
            <label className="block text-sm font-medium text-gray-700 mb-1">Select Local Excel File</label>
            <input
              type="file"
              accept=".xlsx, .xls"
              onChange={handleFileChange}
              className="w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-lg file:border-0 file:text-sm file:font-semibold file:bg-blue-50 file:text-blue-700 hover:file:bg-blue-100 cursor-pointer"
            />
          </div>

          {/* Submit Button */}
          <button
            type="submit"
            disabled={loading}
            className={`w-full py-2.5 px-4 rounded-lg text-white font-medium text-sm transition-colors shadow-sm focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-blue-500 ${
              loading ? 'bg-blue-400 cursor-not-allowed' : 'bg-blue-600 hover:bg-blue-700'
            }`}
          >
            {loading ? 'Processing & Syncing...' : 'Push Data to Cloud'}
          </button>
        </form>

        {/* Status Alerts */}
        {status.message && (
          <div
            className={`mt-4 p-3 rounded-lg text-sm font-medium border ${
              status.type === 'success'
                ? 'bg-green-50 border-green-200 text-green-700'
                : 'bg-red-50 border-red-200 text-red-700'
            }`}
          >
            {status.message}
          </div>
        )}
      </div>
    </div>
  );
}