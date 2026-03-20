import React from 'react';
import {Routes, Route } from 'react-router-dom';
import ProtectRoute from './components/auth/protectedRoute';

import LandingPage from './pages/LandingPage';
import LoginPage from './pages/LoginPage';
import SignupPage from './pages/SignupPage';
import DashboardPage from './pages/DashboardPage';
import EditorPage from './pages/EditorPage';
import ViewBookPage from './pages/ViewBookPage';
import ProfilePage from './pages/ProfilePage';



const App = () => {
  return (
    <div>
      <Routes>

        {/*Public Routes */}
        <Route path='/' element={<LandingPage/>}/>

        
        <Route path='/login' element={<LoginPage/>}/>
        <Route path='/signup' element={<SignupPage/>}/>

        {/* Protected Routes */}
        <Route
            path='/dashboard' 
            element={ <ProtectRoute> <DashboardPage/> </ProtectRoute>} />

        <Route
            path='/editor/:bookId' 
            element={ <ProtectRoute> <EditorPage/> </ProtectRoute>} /> 

        <Route
            path='/view-book/:bookId' 
            element={ <ProtectRoute> <ViewBookPage/> </ProtectRoute>} />

        <Route
            path='/profile' 
            element={ <ProtectRoute> <ProfilePage/> </ProtectRoute>} />  
      </Routes>
    </div>
  )
}

export default App