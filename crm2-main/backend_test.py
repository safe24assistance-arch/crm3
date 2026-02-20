import requests
import sys
import json
from datetime import datetime
from typing import Dict, List

class DolgozoCRMTester:
    def __init__(self, base_url="https://crew-roster-2.preview.emergentagent.com/api"):
        self.base_url = base_url
        self.admin_token = None
        self.recruiter_token = None
        self.tests_run = 0
        self.tests_passed = 0
        self.failed_tests = []
        self.test_data = {}
        
    def run_test(self, name, method, endpoint, expected_status, data=None, token=None, description=""):
        """Run a single API test"""
        url = f"{self.base_url}/{endpoint}"
        headers = {'Content-Type': 'application/json'}
        if token:
            headers['Authorization'] = f'Bearer {token}'
        
        self.tests_run += 1
        print(f"\n🔍 Testing {name}...")
        if description:
            print(f"   Description: {description}")
        
        try:
            if method == 'GET':
                response = requests.get(url, headers=headers, timeout=10)
            elif method == 'POST':
                response = requests.post(url, json=data, headers=headers, timeout=10)
            elif method == 'PUT':
                response = requests.put(url, json=data, headers=headers, timeout=10)
            elif method == 'DELETE':
                response = requests.delete(url, headers=headers, timeout=10)
            
            success = response.status_code == expected_status
            if success:
                self.tests_passed += 1
                print(f"✅ Passed - Status: {response.status_code}")
                try:
                    return True, response.json()
                except:
                    return True, {}
            else:
                print(f"❌ Failed - Expected {expected_status}, got {response.status_code}")
                try:
                    error_detail = response.json().get('detail', 'No error detail')
                    print(f"   Error: {error_detail}")
                except:
                    print(f"   Response: {response.text[:200]}")
                
                self.failed_tests.append({
                    "test": name,
                    "expected": expected_status,
                    "actual": response.status_code,
                    "endpoint": endpoint,
                    "method": method
                })
                return False, {}
                
        except Exception as e:
            print(f"❌ Failed - Error: {str(e)}")
            self.failed_tests.append({
                "test": name,
                "error": str(e),
                "endpoint": endpoint,
                "method": method
            })
            return False, {}
    
    def test_health_and_seed(self):
        """Test basic health and seed data"""
        print("\n" + "="*50)
        print("🏥 HEALTH AND SETUP TESTS")
        print("="*50)
        
        # Health check
        self.run_test("Health Check", "GET", "", 200, description="API osnovni health check")
        
        # Seed data
        success, _ = self.run_test("Seed Data", "POST", "seed", 200, description="Initialize default data")
        
        return success
    
    def test_authentication(self):
        """Test authentication endpoints"""
        print("\n" + "="*50)
        print("🔐 AUTHENTICATION TESTS")
        print("="*50)
        
        # Admin login
        admin_success, admin_response = self.run_test(
            "Admin Login", "POST", "auth/login", 200,
            data={"email": "admin@dolgozocrm.hu", "password": "admin123"},
            description="Test admin credentials"
        )
        
        if admin_success and 'token' in admin_response:
            self.admin_token = admin_response['token']
            self.test_data['admin_user'] = admin_response['user']
            print(f"   Admin token acquired: {self.admin_token[:20]}...")
        else:
            print("❌ Cannot proceed without admin token")
            return False
            
        # Recruiter login
        recruiter_success, recruiter_response = self.run_test(
            "Recruiter Login", "POST", "auth/login", 200,
            data={"email": "toborzo@dolgozocrm.hu", "password": "toborzo123"},
            description="Test recruiter credentials"
        )
        
        if recruiter_success and 'token' in recruiter_response:
            self.recruiter_token = recruiter_response['token']
            self.test_data['recruiter_user'] = recruiter_response['user']
            print(f"   Recruiter token acquired: {self.recruiter_token[:20]}...")
            
        # Test /me endpoint
        self.run_test("Get Me (Admin)", "GET", "auth/me", 200, token=self.admin_token)
        
        # Test invalid login
        self.run_test("Invalid Login", "POST", "auth/login", 401, 
                     data={"email": "admin@dolgozocrm.hu", "password": "wrong"},
                     description="Should reject invalid credentials")
        
        return admin_success
    
    def test_basic_resources(self):
        """Test basic resource endpoints"""
        print("\n" + "="*50)
        print("📦 BASIC RESOURCES TESTS")
        print("="*50)
        
        if not self.admin_token:
            print("❌ No admin token available")
            return False
            
        # Worker types
        success, types_response = self.run_test("Get Worker Types", "GET", "worker-types", 200, token=self.admin_token)
        if success and types_response:
            self.test_data['worker_types'] = types_response
            
        # Positions
        self.run_test("Get Positions", "GET", "positions", 200, token=self.admin_token)
        
        # Statuses
        success, statuses_response = self.run_test("Get Statuses", "GET", "statuses", 200, token=self.admin_token)
        if success and statuses_response:
            self.test_data['statuses'] = statuses_response
            
        # Tags
        self.run_test("Get Tags", "GET", "tags", 200, token=self.admin_token)
        
        # Users (admin only)
        success, users_response = self.run_test("Get Users (Admin)", "GET", "users", 200, token=self.admin_token)
        if success and users_response:
            self.test_data['users'] = users_response
            
        return True
    
    def test_projects_crud(self):
        """Test project CRUD operations with new fields"""
        print("\n" + "="*50)
        print("🏗️ PROJECT CRUD TESTS")
        print("="*50)
        
        if not self.admin_token:
            print("❌ No admin token available")
            return False
        
        # Create project with new fields
        project_data = {
            "name": "Test Berry Raktár Project",
            "client_name": "Berry Logisztika Kft.",
            "date": "2024-12-01",
            "location": "Budapest, Raktár u. 10.",
            "training_location": "Gyártócsarnok B épület",
            "notes": "Teszt projekt megjegyzésekkel",
            "recruiter_ids": []
        }
        
        success, create_response = self.run_test(
            "Create Project", "POST", "projects", 200,
            data=project_data, token=self.admin_token,
            description="Create project with new client_name and training_location fields"
        )
        
        if success and create_response:
            project_id = create_response['id']
            self.test_data['test_project_id'] = project_id
            print(f"   Created project ID: {project_id}")
            
            # Verify new fields in response
            if create_response.get('client_name') == project_data['client_name']:
                print("✅ client_name field working")
            else:
                print("❌ client_name field not working properly")
                
            if create_response.get('training_location') == project_data['training_location']:
                print("✅ training_location field working")
            else:
                print("❌ training_location field not working properly")
        else:
            print("❌ Cannot continue project tests without project creation")
            return False
            
        # Get all projects
        self.run_test("Get All Projects", "GET", "projects", 200, token=self.admin_token)
        
        # Get specific project
        self.run_test("Get Project Details", "GET", f"projects/{project_id}", 200, token=self.admin_token)
        
        # Update project
        update_data = {
            "client_name": "Updated Berry Logisztika Kft.",
            "training_location": "Updated Gyártócsarnok A épület"
        }
        self.run_test("Update Project", "PUT", f"projects/{project_id}", 200,
                     data=update_data, token=self.admin_token,
                     description="Test updating new project fields")
        
        return True
    
    def test_positions_crud(self):
        """Test position CRUD within projects"""
        print("\n" + "="*50)
        print("👔 POSITION CRUD TESTS")
        print("="*50)
        
        project_id = self.test_data.get('test_project_id')
        if not project_id:
            print("❌ No test project available")
            return False
            
        # Create position
        position_data = {
            "name": "Raktáros",
            "headcount": 5,
            "shift_schedule": "2 műszak 6-14/14-22",
            "experience_required": "Min 1 év raktári tapasztalat",
            "qualifications": "Targonca jogosítvány előny",
            "physical_requirements": "Max 20kg emelés",
            "notes": "Gyors tempó szükséges"
        }
        
        success, create_response = self.run_test(
            "Create Position", "POST", f"projects/{project_id}/positions", 200,
            data=position_data, token=self.admin_token,
            description="Create position within project"
        )
        
        if success and create_response:
            position_id = create_response['id']
            self.test_data['test_position_id'] = position_id
            print(f"   Created position ID: {position_id}")
        else:
            return False
            
        # Get positions for project
        self.run_test("Get Project Positions", "GET", f"projects/{project_id}/positions", 200, token=self.admin_token)
        
        # Update position
        update_data = {
            "headcount": 8,
            "shift_schedule": "3 műszak 6-14/14-22/22-6"
        }
        self.run_test("Update Position", "PUT", f"projects/{project_id}/positions/{position_id}", 200,
                     data=update_data, token=self.admin_token)
        
        return True
    
    def test_trials_crud(self):
        """Test trial CRUD within projects with time field"""
        print("\n" + "="*50)
        print("🧪 TRIAL CRUD TESTS")
        print("="*50)
        
        project_id = self.test_data.get('test_project_id')
        if not project_id:
            print("❌ No test project available")
            return False
            
        # Create trial with time field
        trial_data = {
            "date": "2024-12-15",
            "time": "14:30",
            "notes": "Első próbacsoport 14:30-kor"
        }
        
        success, create_response = self.run_test(
            "Create Trial with Time", "POST", f"projects/{project_id}/trials", 200,
            data=trial_data, token=self.admin_token,
            description="Create trial with time field"
        )
        
        if success and create_response:
            trial_id = create_response['id']
            self.test_data['test_trial_id'] = trial_id
            print(f"   Created trial ID: {trial_id}")
            
            # Verify time field in response
            if create_response.get('time') == trial_data['time']:
                print("✅ time field working correctly")
            else:
                print("❌ time field not working properly")
        else:
            return False
            
        # Get trials for project
        self.run_test("Get Project Trials", "GET", f"projects/{project_id}/trials", 200, token=self.admin_token)
        
        # Update trial with new time
        update_data = {
            "date": "2024-12-16",
            "time": "09:00",
            "notes": "Módosított próbacsoport 09:00-kor"
        }
        self.run_test("Update Trial with Time", "PUT", f"projects/{project_id}/trials/{trial_id}", 200,
                     data=update_data, token=self.admin_token,
                     description="Update trial with time field")
        
        return True
    
    def test_worker_operations(self):
        """Test worker creation and assignment"""
        print("\n" + "="*50)
        print("👷 WORKER OPERATIONS TESTS")
        print("="*50)
        
        if not self.admin_token:
            print("❌ No admin token available")
            return False
        
        # Get worker types first
        worker_types = self.test_data.get('worker_types', [])
        if not worker_types:
            print("❌ No worker types available")
            return False
            
        worker_type_id = worker_types[0]['id']
        
        # Create worker with global_status
        worker_data = {
            "name": "Teszt János",
            "phone": "+36301234567",
            "worker_type_id": worker_type_id,
            "position": "Raktáros",
            "position_experience": "2 év raktári munka",
            "category": "Felvitt dolgozók",
            "address": "Budapest",
            "email": "teszt.janos@example.com",
            "experience": "Targoncás jogosítvány",
            "notes": "Megbízható dolgozó",
            "global_status": "Feldolgozatlan"
        }
        
        success, create_response = self.run_test(
            "Create Worker", "POST", "workers", 200,
            data=worker_data, token=self.admin_token,
            description="Create worker with global_status field"
        )
        
        if success and create_response:
            worker_id = create_response['id']
            self.test_data['test_worker_id'] = worker_id
            print(f"   Created worker ID: {worker_id}")
            
            # Verify global_status field
            if create_response.get('global_status') == 'Feldolgozatlan':
                print("✅ global_status field working correctly")
            else:
                print("❌ global_status field not working properly")
        else:
            return False
            
        # Get workers
        self.run_test("Get Workers", "GET", "workers", 200, token=self.admin_token)
        
        # Get specific worker
        self.run_test("Get Worker Details", "GET", f"workers/{worker_id}", 200, token=self.admin_token)
        
        return True
    
    def test_project_worker_assignment(self):
        """Test assigning workers to projects"""
        print("\n" + "="*50)
        print("🔗 PROJECT WORKER ASSIGNMENT TESTS")
        print("="*50)
        
        project_id = self.test_data.get('test_project_id')
        worker_id = self.test_data.get('test_worker_id')
        statuses = self.test_data.get('statuses', [])
        
        if not all([project_id, worker_id, self.admin_token]):
            print("❌ Missing required test data")
            return False
            
        status_id = statuses[0]['id'] if statuses else None
        
        # Add worker to project
        success, _ = self.run_test(
            "Add Worker to Project", "POST", f"projects/{project_id}/workers", 200,
            data={"worker_id": worker_id, "status_id": status_id}, token=self.admin_token,
            description="Assign worker to project"
        )
        
        if not success:
            return False
            
        # Update worker status in project
        if status_id:
            self.run_test(
                "Update Worker Status in Project", "PUT", f"projects/{project_id}/workers/{worker_id}/status", 200,
                data={"status_id": status_id, "notes": "Teszt megjegyzés"}, token=self.admin_token
            )
        
        return True
    
    def test_trial_worker_assignment(self):
        """Test assigning workers to trials"""
        print("\n" + "="*50)
        print("🧪 TRIAL WORKER ASSIGNMENT TESTS")
        print("="*50)
        
        project_id = self.test_data.get('test_project_id')
        trial_id = self.test_data.get('test_trial_id')
        worker_id = self.test_data.get('test_worker_id')
        position_id = self.test_data.get('test_position_id')
        
        if not all([project_id, trial_id, worker_id, self.admin_token]):
            print("❌ Missing required test data")
            return False
            
        # Add worker to trial
        success, _ = self.run_test(
            "Add Worker to Trial", "POST", f"projects/{project_id}/trials/{trial_id}/workers", 200,
            data={"worker_id": worker_id, "position_id": position_id}, token=self.admin_token,
            description="Assign worker to trial"
        )
        
        return success
    
    def test_recruiter_permissions(self):
        """Test recruiter permission restrictions"""
        print("\n" + "="*50)
        print("🔒 RECRUITER PERMISSIONS TESTS")
        print("="*50)
        
        if not self.recruiter_token:
            print("❌ No recruiter token available")
            return False
            
        # Recruiter should not see admin's projects
        success, projects_response = self.run_test(
            "Recruiter Get Projects", "GET", "projects", 200, token=self.recruiter_token,
            description="Recruiter should only see assigned projects"
        )
        
        if success:
            admin_project_id = self.test_data.get('test_project_id')
            recruiter_projects = [p['id'] for p in projects_response]
            if admin_project_id in recruiter_projects:
                print("❌ Recruiter can see admin's project - permission issue")
                return False
            else:
                print("✅ Recruiter permission working - cannot see admin's project")
                
        # Recruiter should not be able to create projects
        self.run_test(
            "Recruiter Create Project (Should Fail)", "POST", "projects", 403,
            data={"name": "Unauthorized Project", "date": "2024-12-01"}, token=self.recruiter_token,
            description="Recruiter should not be able to create projects"
        )
        
        # Recruiter should only see own workers
        self.run_test("Recruiter Get Workers", "GET", "workers", 200, token=self.recruiter_token,
                     description="Recruiter should only see own workers")
        
        return True
    
    def test_ftp_sync_api(self):
        """Test FTP sync related endpoints"""
        print("\n" + "="*50)
        print("☁️ FTP SYNC API TESTS")
        print("="*50)
        
        if not self.admin_token:
            print("❌ No admin token available")
            return False
            
        # Test FTP sync status
        success, status_response = self.run_test(
            "FTP Sync Status", "GET", "sync/status", 200, token=self.admin_token,
            description="Get FTP configuration status"
        )
        
        if success and status_response:
            print(f"   FTP Host: {status_response.get('ftp_host', 'N/A')}")
            print(f"   FTP Configured: {status_response.get('ftp_configured', False)}")
            print(f"   FTP Folder: {status_response.get('ftp_folder', 'N/A')}")
            
            # Only test FTP sync if configured
            if status_response.get('ftp_configured'):
                # Test FTP sync execution
                ftp_success, ftp_response = self.run_test(
                    "FTP Sync Execute", "POST", "sync/ftp", 200, token=self.admin_token,
                    description="Execute FTP sync"
                )
                
                if ftp_success and ftp_response:
                    print(f"   Sync Status: {ftp_response.get('status', 'unknown')}")
                    synced_files = ftp_response.get('synced_files', [])
                    print(f"   Synced Files: {len(synced_files)} files")
                    for file_info in synced_files[:3]:  # Show first 3 files
                        print(f"     - {file_info}")
                else:
                    print("❌ FTP sync execution failed")
                    return False
            else:
                print("ℹ️ FTP not configured, skipping sync execution test")
        else:
            print("❌ FTP status check failed")
            return False
            
        return True
        """Test Excel import endpoints"""
        print("\n" + "="*50)
        print("📊 EXCEL IMPORT TESTS")
        print("="*50)
        
        if not self.admin_token:
            print("❌ No admin token available")
            return False
            
        # Test Excel preview endpoint
        try:
            excel_file_path = "/tmp/test_dolgozok.xlsx"
            with open(excel_file_path, 'rb') as f:
                files = {'file': ('test_dolgozok.xlsx', f, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')}
                headers = {'Authorization': f'Bearer {self.admin_token}'}
                
                print("🔍 Testing Excel Preview...")
                response = requests.post(f"{self.base_url}/workers/import/preview", 
                                       files=files, headers=headers, timeout=15)
                
                if response.status_code == 200:
                    self.tests_passed += 1
                    preview_data = response.json()
                    print(f"✅ Excel Preview Passed - Found {preview_data.get('total_rows', 0)} rows")
                    print(f"   Columns: {preview_data.get('columns', [])}")
                    self.test_data['excel_preview'] = preview_data
                else:
                    print(f"❌ Excel Preview Failed - Status: {response.status_code}")
                    print(f"   Error: {response.text}")
                    self.failed_tests.append({
                        "test": "Excel Preview",
                        "expected": 200,
                        "actual": response.status_code,
                        "endpoint": "workers/import/preview",
                        "method": "POST"
                    })
                    return False
                self.tests_run += 1
                
        except Exception as e:
            print(f"❌ Excel Preview Failed - Error: {str(e)}")
            self.failed_tests.append({
                "test": "Excel Preview",
                "error": str(e),
                "endpoint": "workers/import/preview",
                "method": "POST"
            })
            self.tests_run += 1
            return False
            
        # Test Excel import endpoint
        try:
            worker_types = self.test_data.get('worker_types', [])
            if not worker_types:
                print("❌ No worker types available for import")
                return False
                
            import_settings = {
                "column_mapping": {
                    "name": 0,  # First column
                    "phone": 1, # Second column
                    "email": 2  # Third column if exists
                },
                "worker_type_id": worker_types[0]['id'],
                "category": "Felvitt dolgozók",
                "global_status": "Feldolgozatlan",
                "start_row": 2,
                "apply_same_to_all": True
            }
            
            with open(excel_file_path, 'rb') as f:
                files = {'file': ('test_dolgozok.xlsx', f, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')}
                data = {'settings': json.dumps(import_settings)}
                headers = {'Authorization': f'Bearer {self.admin_token}'}
                
                print("🔍 Testing Excel Import...")
                response = requests.post(f"{self.base_url}/workers/import", 
                                       files=files, data=data, headers=headers, timeout=15)
                
                if response.status_code == 200:
                    self.tests_passed += 1
                    import_result = response.json()
                    print(f"✅ Excel Import Passed - Imported {import_result.get('imported', 0)} workers")
                    print(f"   Skipped: {import_result.get('skipped', 0)}")
                    if import_result.get('errors'):
                        print(f"   Errors: {len(import_result['errors'])}")
                else:
                    print(f"❌ Excel Import Failed - Status: {response.status_code}")
                    print(f"   Error: {response.text}")
                    self.failed_tests.append({
                        "test": "Excel Import",
                        "expected": 200,
                        "actual": response.status_code,
                        "endpoint": "workers/import",
                        "method": "POST"
                    })
                    return False
                self.tests_run += 1
                
        except Exception as e:
            print(f"❌ Excel Import Failed - Error: {str(e)}")
            self.failed_tests.append({
                "test": "Excel Import",
                "error": str(e),
                "endpoint": "workers/import",
                "method": "POST"
            })
            self.tests_run += 1
            return False
        
        return True

    def test_permissions_and_security(self):
        """Test various permission scenarios"""
        print("\n" + "="*50)
        print("🛡️ PERMISSIONS AND SECURITY TESTS")
        print("="*50)
        
        # Test endpoints without authentication
        self.run_test("Unauthorized Access to Users", "GET", "users", 401,
                     description="Should require authentication")
        
        self.run_test("Unauthorized Project Creation", "POST", "projects", 401,
                     data={"name": "Test", "date": "2024-12-01"},
                     description="Should require authentication")
        
        # Test recruiter trying admin operations
        if self.recruiter_token:
            self.run_test("Recruiter Delete Project (Should Fail)", "DELETE", 
                         f"projects/{self.test_data.get('test_project_id')}", 403,
                         token=self.recruiter_token, description="Only admin should delete projects")
        
        return True
    
    def cleanup_test_data(self):
        """Clean up test data"""
        print("\n" + "="*50)
        print("🧹 CLEANUP")
        print("="*50)
        
        if not self.admin_token:
            return
            
        # Delete test worker
        worker_id = self.test_data.get('test_worker_id')
        if worker_id:
            self.run_test("Delete Test Worker", "DELETE", f"workers/{worker_id}", 200, token=self.admin_token)
            
        # Delete test project
        project_id = self.test_data.get('test_project_id')
        if project_id:
            self.run_test("Delete Test Project", "DELETE", f"projects/{project_id}", 200, token=self.admin_token)
    
    def run_all_tests(self):
        """Run all tests in sequence"""
        print("🚀 Starting Dolgozó CRM Backend API Tests")
        print("="*60)
        
        # Test sequence
        test_results = []
        test_results.append(self.test_health_and_seed())
        test_results.append(self.test_authentication())
        test_results.append(self.test_basic_resources())
        test_results.append(self.test_ftp_sync_api())
        test_results.append(self.test_projects_crud())
        test_results.append(self.test_positions_crud())
        test_results.append(self.test_trials_crud())
        test_results.append(self.test_worker_operations())
        test_results.append(self.test_project_worker_assignment())
        test_results.append(self.test_trial_worker_assignment())
        test_results.append(self.test_recruiter_permissions())
        test_results.append(self.test_permissions_and_security())
        
        # Cleanup
        self.cleanup_test_data()
        
        # Print final results
        print("\n" + "="*60)
        print(f"📊 FINAL RESULTS")
        print("="*60)
        print(f"✅ Tests passed: {self.tests_passed}/{self.tests_run}")
        
        if self.failed_tests:
            print(f"\n❌ Failed tests ({len(self.failed_tests)}):")
            for fail in self.failed_tests:
                print(f"   • {fail.get('test', 'Unknown')}: {fail.get('error', 'Status error')}")
        
        success_rate = (self.tests_passed / self.tests_run * 100) if self.tests_run > 0 else 0
        print(f"\n🎯 Success rate: {success_rate:.1f}%")
        
        return success_rate >= 80, self.failed_tests

def main():
    """Main test execution"""
    tester = DolgozoCRMTester()
    success, failed_tests = tester.run_all_tests()
    
    # Return appropriate exit code
    return 0 if success else 1

if __name__ == "__main__":
    sys.exit(main())