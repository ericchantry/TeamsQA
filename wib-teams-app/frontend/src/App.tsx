import React, { useEffect } from 'react';
import { BrowserRouter as Router, Routes, Route } from 'react-router-dom';
import * as microsoftTeams from '@microsoft/teams-js';
import Config from './Config';
import Tab from './Tab';

function App() {
  useEffect(() => {
    // Initialize the Teams SDK
    microsoftTeams.app.initialize().then(() => {
        console.log("Teams SDK Initialized");
    }).catch((err) => {
        console.error("Teams SDK Initialization failed", err);
    });
  }, []);

  return (
    <Router>
      <Routes>
        <Route path="/config" element={<Config />} />
        <Route path="/tab" element={<Tab />} />
        <Route path="*" element={<Tab />} />
      </Routes>
    </Router>
  );
}

export default App;
