import * as React from "react";
import { Button } from "@fluentui/react-components";

interface LoginSectionProps {
  isLoggedIn: boolean;
  onLogin: () => void;
}

const LoginSection: React.FC<LoginSectionProps> = ({ isLoggedIn, onLogin }) => {
  return (
    <div style={{ marginTop: "16px" }}>
      <Button appearance="primary" onClick={onLogin}>
        {isLoggedIn ? "Re-Login" : "Login + Load Files"}
      </Button>
    </div>
  );
};

export default LoginSection;
