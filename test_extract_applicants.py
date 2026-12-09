import unittest

from extract_applicants import field_values, visa_values


class ApplicantRegressionTests(unittest.TestCase):
    def test_expired_visa(self):
        self.assertEqual(visa_values("I have a Golden Visa. It expired last year. I now hold a Green Visa."), ["Green Visa"])

    def test_conditional_visa(self):
        self.assertEqual(visa_values("If I get the job and I have a Green Visa."), [])

    def test_title_between_name_and_contacts(self):
        fields = field_values("Ava Stone\nSystems Engineer\nava@example.com | 2025550101")
        self.assertEqual(fields["Name"], ["Ava Stone"])

    def test_introduction_without_punctuation(self):
        fields = field_values("My name is Ava Stone\nThank you", email=True)
        self.assertEqual(fields["Name"], ["Ava Stone"])


if __name__ == "__main__":
    unittest.main()
