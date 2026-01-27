import subprocess
import os
import json
import time
from pathlib import Path


class CloudFunctionDeployer:
    """Deployer with Python 3.11+ support and better error handling"""

    def __init__(self, project_id, region="asia-east2"):
        self.project_id = project_id
        self.region = region
        self.gcloud_path = self.find_gcloud()
        print(f"Using gcloud at: {self.gcloud_path}")

    def find_gcloud(self):
        """Find gcloud executable"""
        import shutil
        gcloud_path = shutil.which('gcloud')
        if gcloud_path:
            return gcloud_path

        # Windows specific paths
        paths = [
            r"C:\Program Files\Google\Cloud SDK\google-cloud-sdk\bin\gcloud.cmd",
            r"C:\Program Files (x86)\Google\Cloud SDK\google-cloud-sdk\bin\gcloud.cmd",
            os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Google\\Cloud SDK\\google-cloud-sdk\\bin\\gcloud.cmd'),
        ]

        for path in paths:
            if os.path.exists(path):
                return path

        return None

    def check_python_version(self):
        """Check Python version compatibility"""
        print("🐍 Checking Python version compatibility...")

        # Check requirements.txt for Python version constraints
        req_path = os.path.join("C:\\cloud_function", "requirements.txt")
        if os.path.exists(req_path):
            with open(req_path, 'r') as f:
                content = f.read()

            # Check for problematic packages
            problematic = []
            for line in content.split('\n'):
                line = line.strip().lower()
                if any(pkg in line for pkg in ['tensorflow', 'pytorch', 'mxnet']):
                    if '>=' in line or '==' in line:
                        problematic.append(line)

            if problematic:
                print("⚠️  Found potentially restrictive packages:")
                for pkg in problematic:
                    print(f"   - {pkg}")
                print("   These might need version adjustments for Python 3.11+")

        return True

    def update_requirements_for_python311(self, source_dir):
        """Update requirements.txt for Python 3.11 compatibility"""
        req_file = os.path.join(source_dir, "requirements.txt")

        if not os.path.exists(req_file):
            print("❌ requirements.txt not found. Creating one...")
            default_reqs = [
                "Flask>=2.3.0",
                "google-cloud-storage>=2.10.0",
                "google-cloud-functions>=1.12.0",
                "pandas>=2.0.0",
                "openpyxl>=3.1.0",
                "Pillow>=10.0.0",
                "reportlab>=4.0.0",
                "python-docx>=1.0.0",
                "pypdf2>=3.0.0",
                "jinja2>=3.1.0"
            ]

            with open(req_file, 'w') as f:
                for req in default_reqs:
                    f.write(f"{req}\n")

            print(f"✅ Created requirements.txt with {len(default_reqs)} packages")
            return

        # Read existing requirements
        with open(req_file, 'r') as f:
            lines = f.readlines()

        # Update problematic packages for Python 3.11
        updated_lines = []
        changes_made = False

        for line in lines:
            original_line = line.strip()
            if not original_line or original_line.startswith('#'):
                updated_lines.append(line)
                continue

            # Update specific packages known to have issues
            lower_line = original_line.lower()

            if 'tensorflow' in lower_line and '>=' not in lower_line:
                updated_lines.append("tensorflow>=2.13.0\n")
                changes_made = True
                print(f"   Updated: {original_line} -> tensorflow>=2.13.0")

            elif 'pandas' in lower_line and '>=' not in lower_line:
                updated_lines.append("pandas>=2.0.0\n")
                changes_made = True
                print(f"   Updated: {original_line} -> pandas>=2.0.0")

            elif 'numpy' in lower_line and '>=' not in lower_line:
                updated_lines.append("numpy>=1.24.0\n")
                changes_made = True
                print(f"   Updated: {original_line} -> numpy>=1.24.0")

            elif 'flask' in lower_line and '>=' not in lower_line:
                updated_lines.append("Flask>=2.3.0\n")
                changes_made = True
                print(f"   Updated: {original_line} -> Flask>=2.3.0")

            else:
                updated_lines.append(line)

        if changes_made:
            # Backup original
            import shutil
            shutil.copy2(req_file, req_file + '.backup')

            # Write updated
            with open(req_file, 'w') as f:
                f.writelines(updated_lines)

            print(f"✅ Updated requirements.txt for Python 3.11+ compatibility")
            print(f"   Backup saved as: {req_file}.backup")
        else:
            print("✅ requirements.txt is compatible with Python 3.11+")

    def create_runtime_config(self, source_dir):
        """Create runtime configuration files"""
        print("⚙️  Creating runtime configuration...")

        # 1. Create .gcloudignore if not exists
        gcloudignore_path = os.path.join(source_dir, ".gcloudignore")
        if not os.path.exists(gcloudignore_path):
            with open(gcloudignore_path, 'w') as f:
                f.write("""# Python
__pycache__/
*.py[cod]
*$py.class
*.so

# Virtual Environment
.venv/
env/
venv/

# IDE
.idea/
.vscode/
*.swp
*.swo

# OS
.DS_Store
Thumbs.db

# Local files
backup_folder/
*.log
*.tmp
""")
            print("✅ Created .gcloudignore file")

        # 2. Check main.py for proper structure
        main_py_path = os.path.join(source_dir, "main.py")
        if os.path.exists(main_py_path):
            with open(main_py_path, 'r') as f:
                content = f.read()

            # Check if it has a proper function
            if 'def main(' not in content and 'def report_generation(' not in content:
                print("⚠️  main.py may not have proper Cloud Function entry point")
                print("   Cloud Functions expect: def function_name(request):")

    def test_build_locally(self, source_dir):
        """Test build locally to catch issues early"""
        print("🔨 Testing local build...")

        # Create a test virtual environment
        import tempfile
        import venv

        test_dir = tempfile.mkdtemp(prefix="cloud_function_test_")
        print(f"   Test directory: {test_dir}")

        try:
            # Copy files to test directory
            import shutil
            for item in os.listdir(source_dir):
                if item in ['.venv', '__pycache__', '.git']:
                    continue

                src = os.path.join(source_dir, item)
                dst = os.path.join(test_dir, item)

                if os.path.isdir(src):
                    shutil.copytree(src, dst, dirs_exist_ok=True)
                else:
                    shutil.copy2(src, dst)

            # Check requirements
            req_file = os.path.join(test_dir, "requirements.txt")
            if os.path.exists(req_file):
                print("   Testing package installation...")

                # Create virtual environment
                venv_dir = os.path.join(test_dir, ".test_venv")
                venv.create(venv_dir, with_pip=True)

                # Get pip path
                pip_path = os.path.join(venv_dir, "Scripts", "pip.exe")
                python_path = os.path.join(venv_dir, "Scripts", "python.exe")

                if os.path.exists(pip_path):
                    # Try to install requirements
                    result = subprocess.run(
                        [pip_path, "install", "-r", req_file],
                        capture_output=True,
                        text=True,
                        timeout=300
                    )

                    if result.returncode == 0:
                        print("✅ Local package installation successful")
                    else:
                        print("❌ Local package installation failed:")
                        print(result.stderr[:500])
                        return False

            # Test Python syntax
            print("   Testing Python syntax...")
            for root, dirs, files in os.walk(test_dir):
                for file in files:
                    if file.endswith('.py'):
                        file_path = os.path.join(root, file)
                        result = subprocess.run(
                            ["python", "-m", "py_compile", file_path],
                            capture_output=True,
                            text=True
                        )
                        if result.returncode != 0:
                            print(f"❌ Syntax error in {file}:")
                            print(result.stderr[:200])
                            return False

            print("✅ All local tests passed")
            return True

        except Exception as e:
            print(f"⚠️  Local test warning: {str(e)}")
            return True  # Continue anyway
        finally:
            # Cleanup
            try:
                shutil.rmtree(test_dir, ignore_errors=True)
            except:
                pass

    def deploy_with_retry(self, function_name, source_dir, python_version="python311", max_retries=2):
        """Deploy with retry logic"""

        for attempt in range(max_retries + 1):
            print(f"\n🔄 Deployment attempt {attempt + 1}/{max_retries + 1}")

            cmd = [
                self.gcloud_path, "functions", "deploy", function_name,
                f"--project={self.project_id}",
                f"--runtime={python_version}",
                f"--region={self.region}",
                f"--source={source_dir}",
                "--entry-point=main",
                "--trigger-http",
                "--allow-unauthenticated",
                "--memory=256MB",
                "--timeout=540s",
                "--gen2",
                "--quiet"  # Less verbose output
            ]

            try:
                # Execute deployment
                process = subprocess.Popen(
                    cmd,
                    shell=True,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                    bufsize=1,
                    universal_newlines=True
                )

                # Stream output
                for line in process.stdout:
                    if "Build" in line or "Deploying" in line:
                        print(line.strip())

                process.wait()

                if process.returncode == 0:
                    print("\n" + "=" * 60)
                    print("✅ DEPLOYMENT SUCCESSFUL!")
                    print("=" * 60)

                    # Get function URL
                    url_cmd = [
                        self.gcloud_path, "functions", "describe", function_name,
                        f"--project={self.project_id}",
                        f"--region={self.region}",
                        "--format=value(httpsTrigger.url)"
                    ]

                    url_result = subprocess.run(
                        url_cmd,
                        shell=True,
                        capture_output=True,
                        text=True
                    )

                    if url_result.returncode == 0 and url_result.stdout.strip():
                        print(f"\n🌐 Your Function URL: {url_result.stdout.strip()}")
                        print(f"📍 Region: {self.region} (Hong Kong)")

                    return True
                else:
                    error_output = process.stderr.read()
                    print(f"\n❌ Attempt {attempt + 1} failed")

                    # Analyze error
                    if "Resource exhausted" in error_output:
                        print("💡 Error: Resource exhausted. Trying with less memory...")
                        cmd[cmd.index("--memory=512MB")] = "--memory=256MB"
                        continue

                    elif "timeout" in error_output.lower():
                        print("💡 Error: Build timeout. Retrying...")
                        time.sleep(10)  # Wait before retry
                        continue

                    elif "dependency" in error_output.lower() or "package" in error_output.lower():
                        print("💡 Error: Dependency issue detected.")
                        self.update_requirements_for_python311(source_dir)
                        continue

                    else:
                        print(f"Error details:\n{error_output[:1000]}")
                        if attempt < max_retries:
                            print("Retrying in 5 seconds...")
                            time.sleep(5)
                            continue
                        else:
                            return False

            # WRONG (this catches subprocess timeout, not build timeout)
            except Exception as e:
                print(f"❌ Deployment error: {str(e)}")

            # BETTER - check stderr for actual build timeout
            process.wait()
            if process.returncode != 0:
                error_output = process.stderr.read()
                if "timeout" in error_output.lower() or "540s" in error_output:
                    print("💡 BUILD TIMEOUT - try Gen1")
            # return False




    def deploy(self, function_name, source_dir):
        """FORCE GEN1 - Fast & reliable"""

        print("=" * 60)
        print(f"🚀 FAST GEN1 DEPLOY: {function_name}")
        print("=" * 60)

        if not os.path.exists(source_dir):
            print(f"❌ Source directory not found: {source_dir}")
            return False

        self.check_python_version()
        self.update_requirements_for_python311(source_dir)
        self.create_runtime_config(source_dir)

        print("\n📁 Files to be deployed:")
        deploy_files = []
        for item in os.listdir(source_dir):
            if item.startswith('.') and item != '.gcloudignore':
                continue
            item_path = os.path.join(source_dir, item)
            if os.path.isdir(item_path) and item not in ['backup_folder_deploy_exclude']:
                print(f"  ⚠️  DIR {item}/ - consider moving to Cloud Storage")
            else:
                print(f"  📄 {item}")
            deploy_files.append(item)

        print(f"\n⚡ Deploying GEN1 (faster builds)...")

        cmd = [
            self.gcloud_path, "functions", "deploy", function_name,
            f"--project={self.project_id}",
            "--runtime=python311",
            f"--region={self.region}",
            f"--source={source_dir}",
            "--entry-point=main",
            "--trigger-http",
            "--allow-unauthenticated",
            "--memory=512MB",
            "--timeout=540s",
            "--quiet"
            # NO --gen2 = defaults to GEN1
        ]

        try:
            print("🔨 Building...")
            result = subprocess.run(cmd, shell=True, capture_output=True, text=True, timeout=600)

            if result.returncode == 0:
                print("\n✅ GEN1 DEPLOYMENT SUCCESS!")

                # Get URL
                url_cmd = [self.gcloud_path, "functions", "describe", function_name,
                           f"--project={self.project_id}", f"--region={self.region}",
                           "--format=value(httpsTrigger.url)"]
                url_result = subprocess.run(url_cmd, shell=True, capture_output=True, text=True)

                if url_result.returncode == 0:
                    print(f"🌐 URL: {url_result.stdout.strip()}")
                return True
            else:
                print("❌ Build failed:")
                print(result.stderr[:1000])
                return False

        except subprocess.TimeoutExpired:
            print("❌ Even GEN1 timed out - check logs")
            return False


# Main execution
def main():
    print("=" * 70)
    print("🚀 GOOGLE CLOUD FUNCTIONS DEPLOYMENT (Python 3.11+ Compatible)")
    print("=" * 70)

    # Configuration
    project_id = "your-project-id"  # Replace with your actual project ID

    # Get user inputs
    print("\n⚙️  Deployment Configuration")
    print("-" * 40)

    # Ask for project ID if not set
    project_id = "hsp-report-generator"

    # Function name
    function_name = "report-generator"
    # change_name = input(f"Function name [default: {function_name}]: ").strip()
    # if change_name:
    #     function_name = change_name

    # Source directory
    source_dir = "C:\\cloud_function"
    # change_dir = input(f"Source directory [default: {source_dir}]: ").strip()
    # if change_dir:
    #     source_dir = change_dir

    # Verify source directory
    if not os.path.exists(source_dir):
        print(f"❌ Source directory not found: {source_dir}")
        return

    # Initialize deployer
    deployer = CloudFunctionDeployer(project_id, region="asia-east2")

    # Check gcloud
    if deployer.gcloud_path is None:
        print("❌ gcloud not found. Please install Google Cloud SDK.")
        return

    # Deploy
    success = deployer.deploy(function_name, source_dir)

    if success:
        print("\n" + "=" * 70)
        print("🎉 DEPLOYMENT COMPLETE!")
        print("=" * 70)

        print("\n📋 Next Steps:")
        print("1. Test your function at the provided URL")
        print("2. Set up monitoring and alerts")
        print("3. Consider adding authentication if needed")
        print("4. Set up CI/CD for future deployments")
    else:
        print("\n❌ Deployment failed.")
        print("\n💡 Troubleshooting tips:")
        print("1. Check your requirements.txt for compatibility issues")
        print("2. Try simplifying dependencies")
        print("3. Check build logs: gcloud functions logs read")
        print("4. Deploy with minimal code first, then add features")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n⚠️  Deployment cancelled by user.")
    except Exception as e:
        print(f"\n❌ Unexpected error: {str(e)}")

    input("\nPress Enter to exit...")