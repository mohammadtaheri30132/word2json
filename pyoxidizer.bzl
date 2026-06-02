# فایل پیکربندی PyOxidizer برای ساخت EXE ویندوز

def make_exe():
    # مشخص کردن پایتون مورد استفاده
    dist = default_python_distribution()
    
    # تنظیمات打包
    policy = dist.make_python_packaging_policy()
    policy.set_resource_handling_mode("files")
    policy.include_distribution_sources = False
    policy.include_distribution_resources = True
    policy.include_file_resources = True
    
    # تنظیمات اجرایی
    exe = dist.to_python_executable(
        name="Word2Json",
        packaging_policy=policy,
    )
    
    # اضافه کردن کتابخانه‌های مورد نیاز
    exe.add_python_resources(exe.pip_install([
        "python-docx",
        "PyQt5",
        "Pillow"
    ]))
    
    # اضافه کردن فایل اصلی برنامه
    exe.add_python_resources(exe.read_package_root(
        path=".",
        packages=["."]
    ))
    
    return exe

# تنظیمات نهایی برای ساخت
def make_install(exe):
    files = FileManifest()
    files.add_python_resource(".", exe)
    return files

# ثبت تنظیمات برای PyOxidizer
register_target("exe", make_exe)
register_target("install", make_install, depends=["exe"], default=True)

# تنظیمات نهایی
resolve_targets()
