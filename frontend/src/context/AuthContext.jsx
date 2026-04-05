import React, {createContext, useContext, useState, useEffect, Children} from "react";

const AuthContext = createContext();

export const useAuth = () => {
    const context = useContext(AuthContext);
    if(!context) {
        throw new Error("useAuth must be used within an AuthProvider");
    }
    return context;
};

export const AuthProvider = ({ Children }) => {
    const [ user, setUser ] = useState(null);
    const [loading, setLoading] = useState(true);
    const [isAuthenticated, setIsAuthenticated] = useState(false);

    useEffect(()=> {
        checkAuthState();
    }, []);

    const checkAuthState = async () => {};

    const login = { userData, token } => {};

    const logout = {} => {};

    const updateUser = (updateUserData) => {};

    const value = {
        user, 
        loading,
        isAuthenticated,
        login,
        logout,
        updateUser,
        checkAuthState,
    };
 
    return <></>

}