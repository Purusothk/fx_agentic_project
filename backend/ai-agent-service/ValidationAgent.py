
class ValidationAgent:

    def validate_address(self, city, pincode):

        if city == "Chennai" and pincode.startswith("56"):
            return "Mismatch detected"

        return "Valid"
