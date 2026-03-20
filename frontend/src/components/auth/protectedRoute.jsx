import React from 'react'
import {Navigate, useLocation } from 'react-router-dom';

const protectedRoute = ({children}) => {

    const isAuthenticated = true;
    const loading = false;
    const location = useLocation();

    if(loading) {
        return <div>loading......</div>
    }

    if(!isAuthenticated){
        return <Navigate to='/login' state={{from: location }} replace/>
    }
  return children;
}

export default protectedRoute